from docx import Document
from pptx import Presentation
from pptx.util import Inches

from weekly_report_processor import (
    _apply_report_preferences, _canonical_title, _meeting_cell, _normalize_body_hierarchy,
    _template_projects, _title_score, build_weekly_meeting_document, process_weekly_report,
)


def test_chaos_product_and_bank_project_have_separate_meeting_sections(tmp_path):
    assert _title_score("南京银行", "混沌测试")[0] == 0
    source = tmp_path / "混合周报.pptx"
    presentation = Presentation()
    for title, progress in [
        ("南京银行", "支付系统测试准备"),
        ("混沌测试", "本周混沌测试项目情况：\n暂无。"),
        ("广西团队", "团队工作安排"),
    ]:
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        slide.shapes.add_textbox(0, 0, Inches(8), Inches(1)).text = f"{title}（汇报人：王璐）"
        slide.shapes.add_textbox(0, Inches(1), Inches(1), Inches(4)).text = "本周进度"
        slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(4)).text = progress
    presentation.save(source)
    result = process_weekly_report([(source, source.name)], [])
    target = tmp_path / "周例会.docx"
    build_weekly_meeting_document(result, target)
    paragraphs = _meeting_cell(Document(target)).paragraphs
    headings = [i for i, p in enumerate(paragraphs) if "（汇报人：" in p.text]
    sections = {}
    for start, end in zip(headings, headings[1:] + [len(paragraphs)]):
        title = paragraphs[start].text.split("、", 1)[1].split("（汇报人：")[0]
        sections[title] = "\n".join(p.text for p in paragraphs[start + 1:end])
    assert "支付系统测试准备" in sections["南京银行混沌测试"]
    assert "暂无。" not in sections["南京银行混沌测试"]
    assert "本周混沌测试项目情况" in sections["混沌测试"]
    assert "暂无。" in sections["混沌测试"]
    assert "支付系统测试准备" not in sections["混沌测试"]


def project(title, reporter="", source=True):
    return {"title": title, "key": _canonical_title(title), "reporter": reporter,
            "slides": [{"reporter": reporter}] if source else []}


def test_preferences_filter_group_and_align():
    deck = [project("咖啡指数", "郑乐园"), project("其他项目"),
            project("墨巡MiciusOps智能运维平台"), project("AI大脑"),
            project("墨巡AIops", "郑乐园"), project("金智维K-Loghub日志平台")]
    guangxi = {**project("广西团队"), "meeting_only": "guangxi"}
    actual, meeting = _apply_report_preferences(deck, [guangxi] + list(reversed(deck)))
    assert [p["title"] for p in actual] == ["咖啡指数", "AI大脑", "墨巡AIops", "其他项目", "金智维K-Loghub日志平台"]
    assert [p["key"] for p in meeting[:-1]] == [p["key"] for p in actual]
    assert meeting[-1] is guangxi
    assert actual[-1]["reporter"] == "李礼辛"


def test_old_brain_template_uses_new_project_name_and_reporter():
    assert _canonical_title("数据大脑") == _canonical_title("AI大脑")
    for projects in _template_projects():
        assert [(p["title"], p["reporter"]) for p in projects if p["key"] == _canonical_title("数据大脑")] == [
            ("AI大脑", "郑乐园")
        ]


def test_bold_heading_has_no_inherited_indent():
    slide = Presentation().slides.add_slide(Presentation().slide_layouts[6])
    paragraph = slide.shapes.add_textbox(0, 0, Inches(5), Inches(1)).text_frame.paragraphs[0]
    paragraph.text = "采购、报价与订单管理"
    paragraph.runs[0].font.bold = True
    paragraph._p.get_or_add_pPr().set("marL", "304800")
    item = {"text": paragraph.text, "xml": paragraph._p}
    result = _normalize_body_hierarchy([item])[0]["xml"].get_or_add_pPr()
    assert result.get("marL") == "0"
    assert result.get("indent") == "0"


def test_reporter_defaults_apply_to_both_outputs():
    for title, expected in [
        ("前端周报", "林宇萍"), ("K-Loghub日志", "李礼辛"), ("咖啡指数", "郑乐园"),
        ("应急项目", "郑乐园"), ("中信证券", "郑乐园"), ("绿证平台", "郑乐园"),
        ("阳江项目", "李礼辛"),
    ]:
        for source in ([], [{"reporter": "待补充"}], [{"reporter": ""}]):
            item = {**project(title, "旧模板姓名"), "slides": source}
            deck, meeting = _apply_report_preferences([dict(item)], [dict(item)])
            assert deck[0]["reporter"] == meeting[0]["reporter"] == expected


def test_explicit_source_reporter_takes_priority():
    for title in ("前端周报", "K-Loghub日志", "咖啡指数", "应急", "中信证券", "绿证", "阳江"):
        item = {**project(title), "slides": [{"reporter": "本周汇报人"}]}
        deck, meeting = _apply_report_preferences([dict(item)], [dict(item)])
        assert deck[0]["reporter"] == meeting[0]["reporter"] == "本周汇报人"
