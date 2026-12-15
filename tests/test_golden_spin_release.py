import unittest
from datetime import datetime, timezone
from unittest.mock import patch

from fastapi.testclient import TestClient

import server


class GoldenSpinReleaseTest(unittest.TestCase):
    def test_release_boundary(self):
        # 不启动与页面无关的 Jira 生命周期，也不修改系统时钟。
        client = TestClient(server.app)
        paths = [
            "/golden-spin",
            "/static/pages/golden-spin.html?v=old",
            "/static/pages/golden-spin.css",
            "/static/pages/golden-spin.js",
            "/static/pages/golden-spin/scene.js",
            "/static/pages/golden-spin/poses-winter.webp",
            "/static/pages/golden-spin/great-vibes.woff2",
        ]
        with patch.object(server, "datetime", wraps=datetime) as clock:
            for instant, available in [
                (datetime(2026, 12, 20, 15, 59, 59, tzinfo=timezone.utc), False),
                (datetime(2026, 12, 20, 16, 0, tzinfo=timezone.utc), True),
                (datetime(2027, 1, 1, tzinfo=timezone.utc), True),
            ]:
                clock.now.return_value = instant
                with self.subTest(instant=instant):
                    response = client.get("/api/ui-config")
                    self.assertEqual(response.headers["cache-control"], "no-store")
                    self.assertIs(response.json()["golden_spin_available"], available)
                    self.assertEqual(response.json()["golden_spin_wait_seconds"], 0 if available else 1)
                    for path in paths:
                        self.assertEqual(client.get(path).status_code, 200 if available else 404, path)
                    self.assertEqual(client.get("/").status_code, 200)
                    self.assertEqual(client.get("/static/pages/invoice.html").status_code, 200)
        client.close()
