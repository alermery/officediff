from __future__ import annotations

import re
import struct
import unittest
import xml.etree.ElementTree as ET
from pathlib import Path

ADDIN = Path(__file__).resolve().parent.parent / "src" / "officediff" / "addin"
NS = {"a": "http://schemas.microsoft.com/office/appforoffice/1.1"}
XSI = "{http://www.w3.org/2001/XMLSchema-instance}type"

EXPECTED = {
    "manifest-word.xml": ("Document", "word"),
    "manifest-excel.xml": ("Workbook", "excel"),
    "manifest-powerpoint.xml": ("Presentation", "powerpoint"),
}


class AddinTests(unittest.TestCase):
    def test_manifests(self):
        ids = set()
        for name, (host, query) in EXPECTED.items():
            path = ADDIN / name
            self.assertTrue(path.is_file(), name)
            root = ET.parse(path).getroot()
            self.assertEqual(root.tag, "{http://schemas.microsoft.com/office/appforoffice/1.1}OfficeApp")
            self.assertEqual(root.get(XSI), "TaskPaneApp")
            guid = root.findtext("a:Id", namespaces=NS)
            self.assertRegex(guid, r"^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$")
            ids.add(guid)
            self.assertEqual(root.findtext("a:Version", namespaces=NS), "1.0.0.0")
            self.assertEqual(root.findtext("a:ProviderName", namespaces=NS), "officediff")
            self.assertEqual(root.findtext("a:DefaultLocale", namespaces=NS), "zh-CN")
            self.assertIn("officediff", root.find("a:DisplayName", NS).get("DefaultValue"))
            self.assertTrue(root.find("a:Description", NS).get("DefaultValue"))
            self.assertTrue(root.find("a:IconUrl", NS).get("DefaultValue").endswith("/assets/icon-32.png"))
            self.assertTrue(root.find("a:HighResolutionIconUrl", NS).get("DefaultValue").endswith("/assets/icon-64.png"))
            self.assertEqual(root.find("a:Hosts/a:Host", NS).get("Name"), host)
            src = root.find("a:DefaultSettings/a:SourceLocation", NS).get("DefaultValue")
            self.assertTrue(src.endswith(f"/taskpane.html?office=1&host={query}"), src)
            self.assertTrue(src.startswith("https://localhost:8765/"))
            self.assertEqual(root.findtext("a:Permissions", namespaces=NS), "ReadDocument")
            self.assertIn("https://localhost:8765", [e.text for e in root.findall("a:AppDomains/a:AppDomain", NS)])
        self.assertEqual(len(ids), len(EXPECTED), "每个宿主需要不同的 Id")

    def test_assets(self):
        sizes = {16: "icon-16.png", 32: "icon-32.png", 64: "icon-64.png", 80: "icon-80.png"}
        for size, name in sizes.items():
            data = (ADDIN / "assets" / name).read_bytes()
            self.assertTrue(data.startswith(b"\x89PNG\r\n\x1a\n"), name)
            width, height = struct.unpack(">II", data[16:24])
            self.assertEqual((width, height), (size, size))

    def test_taskpane_page(self):
        html = (ADDIN / "taskpane.html").read_text(encoding="utf-8")
        self.assertIn("<!doctype html>", html)
        self.assertIn('lang="zh-CN"', html)
        self.assertIn("/api/diff", html)
        self.assertIn("/api/info", html)
        self.assertIn("getFileAsync", html)
        self.assertIn("Office.FileType.Compressed", html)
        self.assertIn("用当前打开的文档", html)
        self.assertIn("开始对比", html)
        self.assertIn("只包含差异内容", html)
        for marker in ("跟踪当前文档", "自动检查", "记录为新版本", "版本记录", "/api/track/check",
                       "/api/track/commit", "/api/track/compare", "/api/track/forget", "对比当前",
                       "与上一版"):
            self.assertIn(marker, html)
        # completely self-contained: no external css/images, only office.js is remote
        self.assertNotRegex(html, r"<link[^>]+href=")
        self.assertNotRegex(html, r"<img[^>]+src=")
        self.assertEqual(re.findall(r'(?:src|href)="https?://', html), [])
        externals = set(re.findall(r"https://[A-Za-z0-9./_:-]+", html))
        self.assertEqual(externals, {
            "https://appsforoffice.microsoft.com/lib/1/hosted/office.js",  # only when ?office=1
            "https://localhost:8765",                                        # placeholder text
        })
        self.assertIn("get('office')", html)
        self.assertIn("浏览器模式", html)


if __name__ == "__main__":
    unittest.main()
