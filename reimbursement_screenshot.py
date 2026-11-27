"""Read and review reimbursement approval screenshots locally."""
from datetime import datetime
from decimal import Decimal
from io import BytesIO
import re
import unicodedata

import numpy as np
from PIL import Image, UnidentifiedImageError
from pydantic import BaseModel
from rapidocr_onnxruntime import RapidOCR

from reimbursement_generator import LABELS, Reimbursement, ReimbursementDetail

HEADER_KEYS = {"reimbursement_number", "claimant", "department", "report_date",
               "total_amount", "contract_number", "notes"}
DETAIL_KEYS = {"类型": "type", "用途": "purpose", "合计金额": "amount"}
MONEY = re.compile(r"(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d{1,2})?")
REQUIRED = {"reimbursement_number": "报销编号", "claimant": "报销人",
            "department": "所属部门", "report_date": "填报日期", "total_amount": "报销总金额"}


class ReviewedForm(BaseModel):
    fields: dict[str, str]
    details: list[dict[str, str]]


def parse_rows(rows):
    fields, details = {}, []
    in_details = False
    for index, (label, value) in enumerate(rows):
        if re.fullmatch(r"报销明细\d*", label):
            in_details = True
            if label != "报销明细":
                details.append({})
            continue
        if label.startswith("全文评论"):
            break
        mapping = DETAIL_KEYS if in_details else LABELS
        key = mapping.get(label)
        if not key and index + 1 < len(rows):
            key = mapping.get(label + rows[index + 1][0])
        if not key or not in_details and key not in HEADER_KEYS:
            continue
        if key in ("amount", "total_amount"):
            value = value.replace("，", ",").strip()
            value = value.replace(",", "") if MONEY.fullmatch(value) else ""
        if in_details:
            if not details:
                details.append({})
            details[-1][key] = value
        else:
            fields[key] = value
    missing = [label for key, label in REQUIRED.items() if not fields.get(key)]
    return {"fields": fields, "details": details, "missing": missing}


def recognize_image(data):
    try:
        image = Image.open(BytesIO(data))
        if image.format not in ("JPEG", "PNG") or image.width * image.height > 45_000_000:
            raise ValueError("请选择不超过 4500 万像素的 PNG 或 JPEG 图片")
        image = image.convert("RGB")
    except (UnidentifiedImageError, OSError, Image.DecompressionBombError) as exc:
        raise ValueError("图片无法读取，请重新选择 PNG 或 JPEG 截图") from exc

    engine = RapidOCR(intra_op_num_threads=2, inter_op_num_threads=1)
    words = []
    # Overlap tiles, assigning every text centre to exactly one tile.
    for top in range(0, image.height, 900):
        bottom = min(top + 1020, image.height)
        tile = np.asarray(image.crop((0, top, image.width, bottom)))
        boxes, _ = engine(tile, det_limit_side_len=1600, det_limit_type="max")
        for box, word, _ in boxes or []:
            y = sum(p[1] for p in box) / 4
            if (top and y < 60) or (bottom < image.height and y >= 960):
                continue
            height = max(p[1] for p in box) - min(p[1] for p in box)
            words.append((top + y, min(p[0] for p in box), height, word.strip()))
        if bottom == image.height:
            break

    groups = []
    for y, x, height, word in sorted(words):
        if not groups or y - groups[-1][0] > height * 0.55:
            groups.append((y, []))
        groups[-1][1].append((x, word))
    rows = []
    for _, group in groups:
        parts = [s for _, s in sorted(group)]
        label, _, inline = re.split(r"([：:])", parts[0], maxsplit=1) if re.search(r"[：:]", parts[0]) else (parts[0], "", "")
        label = unicodedata.normalize("NFKC", re.sub(r"\s+", "", label))
        rows.append((label, "".join([inline, *parts[1:]]).strip()))
    return parse_rows(rows)


def reviewed_reimbursement(form):
    fields = {k: v.strip() for k, v in form.fields.items() if k in HEADER_KEYS}
    for key, label in REQUIRED.items():
        if not fields.get(key):
            raise ValueError(f"请填写{label}")
    try:
        date = datetime.strptime(fields["report_date"], "%Y-%m-%d")
    except ValueError as exc:
        raise ValueError("填报日期格式应为 YYYY-MM-DD") from exc

    def amount(value):
        if not MONEY.fullmatch(value):
            raise ValueError("金额须为非负数，最多保留两位小数")
        result = Decimal(value.replace(",", ""))
        if result > Decimal("999999.99"):
            raise ValueError("金额超过报销单模板上限")
        return result

    total = amount(fields["total_amount"])
    items = []
    for row in form.details:
        if not row.get("purpose", "").strip() or not row.get("type", "").strip():
            raise ValueError("请补全每条明细的类型和用途")
        items.append(ReimbursementDetail(row["type"].strip(), row["purpose"].strip(), amount(row.get("amount", ""))))
    if not items or sum(item.amount for item in items) != total:
        raise ValueError("请核对报销总金额和明细合计，并至少填写一条明细")
    return Reimbursement(fields, items), date
