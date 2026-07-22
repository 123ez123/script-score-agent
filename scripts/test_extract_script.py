#!/usr/bin/env python3
"""剧本文字提取工具的基础回归测试。"""

from __future__ import annotations

import importlib.util
import tempfile
import unittest
import zipfile
from pathlib import Path


SCRIPT_PATH = Path(__file__).with_name("extract_script.py")
SPEC = importlib.util.spec_from_file_location("extract_script", SCRIPT_PATH)
if SPEC is None or SPEC.loader is None:
    raise RuntimeError("无法加载 extract_script.py")
MODULE = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(MODULE)


class ExtractScriptTests(unittest.TestCase):
    """覆盖纯文本、DOCX 和 FDX 三种不依赖外部库的格式。"""

    def test_plain_text(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "短片.md"
            path.write_text("第一场\n人物推开门。", encoding="utf-8")
            text, metadata = MODULE.extract(path)
        self.assertIn("人物推开门", text)
        self.assertEqual(metadata["suffix"], ".md")

    def test_docx_xml(self) -> None:
        document_xml = """<?xml version="1.0" encoding="UTF-8"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>第一场  森林  日</w:t></w:r></w:p>
    <w:p><w:r><w:t>小鹿抬起头。</w:t></w:r></w:p>
  </w:body>
</w:document>"""
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "短片.docx"
            with zipfile.ZipFile(path, "w") as archive:
                archive.writestr("word/document.xml", document_xml)
            text, _ = MODULE.extract(path)
        self.assertIn("第一场", text)
        self.assertIn("小鹿抬起头", text)

    def test_fdx_paragraph_types(self) -> None:
        fdx = """<?xml version="1.0" encoding="UTF-8"?>
<FinalDraft><Content>
  <Paragraph Type="Scene Heading"><Text>内景 森林小屋 日</Text></Paragraph>
  <Paragraph Type="Action"><Text>门突然打开。</Text></Paragraph>
</Content></FinalDraft>"""
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "短片.fdx"
            path.write_text(fdx, encoding="utf-8")
            text, _ = MODULE.extract(path)
        self.assertIn("【Scene Heading】", text)
        self.assertIn("门突然打开", text)


if __name__ == "__main__":
    unittest.main()
