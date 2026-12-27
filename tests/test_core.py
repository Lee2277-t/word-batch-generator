# -*- coding: utf-8 -*-
"""Word 黄色高亮模板批量生成工具自动化测试套件（基于标准库 unittest）。"""

from __future__ import annotations

import contextlib
import datetime
import io
import json
import sys
import tempfile
import types
import unittest
from unittest import mock
import zipfile
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import docx
import lxml.etree as ET
import openpyxl

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import cli  # noqa: E402
import core  # noqa: E402

W_NS = core.W_NS
NS = core.NS


def _create_synthetic_docx(
    docx_path: Path,
    document_xml: str,
    header1_xml: Optional[str] = None,
    extra_parts: Optional[Dict[str, bytes]] = None,
) -> Path:
    """构造最小化且结构完整的合成 .docx 测试文件。"""
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        + (
            '<Override PartName="/word/header1.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'
            if header1_xml is not None
            else ""
        )
        + "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="word/document.xml"/>'
        "</Relationships>"
    )
    doc_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + (
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" '
            'Target="header1.xml"/>'
            if header1_xml is not None
            else ""
        )
        + "</Relationships>"
    )

    with zipfile.ZipFile(docx_path, "w", zipfile.ZIP_DEFLATED) as zout:
        zout.writestr("[Content_Types].xml", content_types.encode("utf-8"))
        zout.writestr("_rels/.rels", root_rels.encode("utf-8"))
        zout.writestr("word/_rels/document.xml.rels", doc_rels.encode("utf-8"))
        zout.writestr("word/document.xml", document_xml.encode("utf-8"))
        if header1_xml is not None:
            zout.writestr("word/header1.xml", header1_xml.encode("utf-8"))
        if extra_parts:
            for name, payload in extra_parts.items():
                zout.writestr(name, payload)
    return docx_path


def _create_standard_synthetic_template(docx_path: Path) -> Path:
    """构造包含碎片化高亮 run、段落级高亮以及页眉高亮的合成模板。"""
    document_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}">
  <w:body>
    <w:p>
      <w:pPr>
        <w:rPr>
          <w:highlight w:val="yellow"/>
        </w:rPr>
      </w:pPr>
      <w:r>
        <w:rPr><w:highlight w:val="yellow"/></w:rPr>
        <w:t>函证索引号：</w:t>
      </w:r>
      <w:proofErr w:type="spellStart"/>
      <w:r>
        <w:rPr><w:highlight w:val="yellow"/></w:rPr>
        <w:t>IDX-</w:t>
      </w:r>
      <w:bookmarkStart w:id="0" w:name="_GoBack"/>
      <w:bookmarkEnd w:id="0"/>
      <w:proofErr w:type="spellEnd"/>
      <w:r>
        <w:rPr><w:highlight w:val="yellow"/></w:rPr>
        <w:t>1</w:t>
      </w:r>
    </w:p>
    <w:p>
      <w:pPr>
        <w:rPr>
          <w:highlight w:val="yellow"/>
        </w:rPr>
      </w:pPr>
      <w:r><w:t>说明：本段仅段尾标记含黄色高亮。</w:t></w:r>
    </w:p>
  </w:body>
</w:document>
"""
    header1_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="{W_NS}">
  <w:p>
    <w:r><w:t>客户：</w:t></w:r>
    <w:r>
      <w:rPr><w:highlight w:val="yellow"/></w:rPr>
      <w:t>甲公司</w:t>
    </w:r>
  </w:p>
</w:hdr>
"""
    return _create_synthetic_docx(
        docx_path,
        document_xml=document_xml,
        header1_xml=header1_xml,
        extra_parts={"word/media/keep_me.bin": b"\x89PNG\r\n\x1a\nDUMMY"},
    )


def _create_multi_field_template(docx_path: Path) -> Path:
    """构造带索引号、单位名称、账号、余额与页眉的合成模板，用于批量和 CLI 测试。"""
    document_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}">
  <w:body>
    <w:p>
      <w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>函证索引号：IDX-1</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>甲公司</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>账号：</w:t></w:r>
      <w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>03006044211</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>余额：</w:t></w:r>
      <w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>1,000.01</w:t></w:r>
    </w:p>
  </w:body>
</w:document>
"""
    header1_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="{W_NS}">
  <w:p>
    <w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>IDX-1</w:t></w:r>
  </w:p>
</w:hdr>
"""
    return _create_synthetic_docx(docx_path, document_xml=document_xml, header1_xml=header1_xml)


def _create_synthetic_excel(xlsx_path: Path) -> Path:
    """构造含可见行、隐藏行、重名冲突行与文件名非法字符的合成 .xlsx。"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "清单"
    ws.append(["索引号", "单位名称-最新名称", "账号", "余额", "分组"])

    rows_data: List[Tuple[List[object], bool]] = [
        (["IDX-1", "甲公司", "03006044211", 1000.005, "华东/区"], False),
        # 与第 2 行同索引号、同单位名称、同分组，触发同批次重名顺延 _2
        (["IDX-1", "甲公司", "0701280000007092000000", 33037.31, "华东/区"], False),
        # 隐藏行，且单位名称包含全部 Windows 非法字符
        (["IDX-3", '乙:公司*测?试"<>|', "000123", 500.0, "华南\\区"], True),
        # 隐藏行，且分组为空，验证回退到 "未分组"
        (["IDX-4", "丙公司", "000456", 300.5, None], True),
        # 可见行，索引号含多种 Windows 非法字符
        (['IDX/5:a*b?c"d<e>f|g', "丁公司", "000789", 88.88, "华北:区"], False),
    ]

    for row_idx, (vals, is_hidden) in enumerate(rows_data, start=2):
        for col_idx, val in enumerate(vals, start=1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            # 对账号列显式设为文本，确保前导零原样保存
            if col_idx == 3:
                cell.number_format = "@"
        if is_hidden:
            ws.row_dimensions[row_idx].hidden = True

    wb.save(xlsx_path)
    wb.close()
    return xlsx_path


def _inspect_docx_xml(docx_path: Path) -> Tuple[Dict[str, str], int]:
    """读取 .docx 各主要 XML 部件的纯文本，并统计所有 <w:highlight> 节点总数。"""
    texts: Dict[str, str] = {}
    highlight_count = 0
    with zipfile.ZipFile(docx_path, "r") as zin:
        for part_name in core._list_target_xml_parts(zin.namelist()):
            root = ET.fromstring(zin.read(part_name))
            highlight_count += len(root.xpath(".//w:highlight", namespaces=NS))
            part_text = "".join(t.text or "" for t in root.xpath(".//w:t", namespaces=NS))
            texts[part_name] = part_text
    return texts, highlight_count


def _extract_paragraphs(docx_path: Path, part_name: str = "word/document.xml") -> List[str]:
    """按段落提取指定 XML 部件的文本列表。"""
    with zipfile.ZipFile(docx_path, "r") as zin:
        root = ET.fromstring(zin.read(part_name))
    paragraphs: List[str] = []
    for p in root.xpath(".//w:p", namespaces=NS):
        paragraphs.append("".join(t.text or "" for t in p.xpath(".//w:t", namespaces=NS)))
    return paragraphs


class TestSyntheticDocxHighlights(unittest.TestCase):
    """场景 1：合成 .docx 碎片化高亮 run 合并、段落级与页眉高亮清除测试。"""

    def test_fragmented_runs_merge_and_clear_all_highlights(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            tpl_path = _create_standard_synthetic_template(tmp_dir / "template.docx")

            slots = core.scan_docx_highlights(str(tpl_path))
            # 正文 3 个碎片 run 合并为 1 个槽位，页眉 1 个槽位，共 2 个槽位
            self.assertEqual(len(slots), 2)

            body_slot, header_slot = slots
            self.assertEqual(body_slot.slot_id, 0)
            self.assertEqual(body_slot.part_name, "word/document.xml")
            self.assertEqual(body_slot.location, "正文 第1段")
            self.assertEqual(body_slot.run_count, 3)
            self.assertEqual(body_slot.original_text, "函证索引号：IDX-1")
            self.assertEqual(body_slot.prefix, "函证索引号：")
            self.assertEqual(body_slot.sample_value, "IDX-1")

            self.assertEqual(header_slot.slot_id, 1)
            self.assertEqual(header_slot.part_name, "word/header1.xml")
            self.assertEqual(header_slot.location, "页眉1 第1段")
            self.assertEqual(header_slot.run_count, 1)
            self.assertEqual(header_slot.original_text, "甲公司")

            mappings = [
                core.FieldMapping(
                    slot_id=0,
                    part_name="word/document.xml",
                    location=body_slot.location,
                    original_text=body_slot.original_text,
                    prefix="函证索引号：",
                    suffix="",
                    column="索引号",
                    fmt="text",
                    enabled=True,
                ),
                core.FieldMapping(
                    slot_id=1,
                    part_name="word/header1.xml",
                    location=header_slot.location,
                    original_text=header_slot.original_text,
                    prefix="",
                    suffix="",
                    column="单位名称",
                    fmt="text",
                    enabled=True,
                ),
            ]
            row = core.ExcelRow(
                row_number=2,
                hidden=False,
                values={"索引号": "NEW-999", "单位名称": "杭州新锐科技有限公司"},
                display_values={"索引号": "NEW-999", "单位名称": "杭州新锐科技有限公司"},
            )

            out_path = tmp_dir / "out.docx"
            tpl_bytes = core.read_template_bytes_map(str(tpl_path))
            replaced, removed = core.generate_single_docx(
                template_bytes_map=tpl_bytes,
                out_path=str(out_path),
                row=row,
                mappings=mappings,
                remove_highlights=True,
            )

            self.assertEqual(replaced, 2)
            # 3 个正文 run + 2 个正文段尾 pPr/rPr + 1 个页眉 run = 6 处黄色高亮
            self.assertEqual(removed, 6)

            texts, remaining_hl = _inspect_docx_xml(out_path)
            self.assertEqual(remaining_hl, 0)

            body_paragraphs = _extract_paragraphs(out_path, "word/document.xml")
            # 确认替换文本无重复、无旧碎片残留
            self.assertEqual(body_paragraphs[0], "函证索引号：NEW-999")
            self.assertEqual(body_paragraphs[0].count("NEW-999"), 1)
            self.assertNotIn("IDX-", texts["word/document.xml"])

            header_paragraphs = _extract_paragraphs(out_path, "word/header1.xml")
            self.assertEqual(header_paragraphs[0], "客户：杭州新锐科技有限公司")
            self.assertNotIn("甲公司", texts["word/header1.xml"])

            # 确认非 XML 附件字节原样保留
            with zipfile.ZipFile(out_path, "r") as zin:
                self.assertEqual(
                    zin.read("word/media/keep_me.bin"),
                    b"\x89PNG\r\n\x1a\nDUMMY",
                )

    def test_keep_highlights_and_break_splits_slots(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            doc_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}">
  <w:body>
    <w:p>
      <w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>第一段</w:t></w:r>
      <w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:br/></w:r>
      <w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>第二段</w:t></w:r>
    </w:p>
  </w:body>
</w:document>
"""
            tpl_path = _create_synthetic_docx(tmp_dir / "br.docx", doc_xml)
            slots = core.scan_docx_highlights(str(tpl_path))
            # 含 <w:br/> 的 run 应打断合并，识别为 2 个独立槽位
            self.assertEqual(len(slots), 2)
            self.assertEqual([s.original_text for s in slots], ["第一段", "第二段"])

            out_path = tmp_dir / "keep.docx"
            tpl_bytes = core.read_template_bytes_map(str(tpl_path))
            row = core.ExcelRow(2, False, {"A": "替换A"}, {"A": "替换A"})
            mappings = [
                core.FieldMapping(0, "word/document.xml", slots[0].location, "第一段", column="A", enabled=True),
            ]
            replaced, removed = core.generate_single_docx(
                tpl_bytes, str(out_path), row, mappings, remove_highlights=False
            )
            self.assertEqual(replaced, 1)
            self.assertEqual(removed, 0)
            _, remaining_hl = _inspect_docx_xml(out_path)
            self.assertEqual(remaining_hl, 3)


class TestFormatValue(unittest.TestCase):
    """场景 2：数值与前导零格式测试。"""

    def test_leading_zeros_preserved(self) -> None:
        self.assertEqual(core.format_value("03006044211", "text"), "03006044211")
        self.assertEqual(
            core.format_value("0701280000007092000000", "text"),
            "0701280000007092000000",
        )
        self.assertEqual(core.format_value("  03006044211  ", "text"), "03006044211")
        self.assertEqual(core.format_value("  03006044211  ", "raw"), "  03006044211  ")

    def test_round_half_up_and_currency_formats(self) -> None:
        self.assertEqual(core.format_value(1.005, "number_2"), "1.01")
        self.assertEqual(core.format_value("1.005", "number_2"), "1.01")
        self.assertEqual(core.format_value("2.675", "number_2"), "2.68")
        self.assertEqual(core.format_value("1.005", "number_plain_2"), "1.01")
        self.assertEqual(core.format_value(33037.31, "number_2"), "33,037.31")
        self.assertEqual(core.format_value(1231819.36, "number_2"), "1,231,819.36")
        self.assertEqual(core.format_value("¥1,231,819.365", "number_2"), "1,231,819.37")
        self.assertEqual(core.format_value("￥999.995", "number_plain_2"), "1000.00")
        self.assertEqual(core.format_value(1234.5, "integer"), "1,235")

    def test_negative_numbers_and_text_fallbacks(self) -> None:
        self.assertEqual(core.format_value(-1.005, "number_2"), "-1.01")
        self.assertEqual(core.format_value(-33037.31, "number_2"), "-33,037.31")
        self.assertEqual(core.format_value(-1000.5, "integer"), "-1,001")
        self.assertEqual(core.format_value("无余额", "number_2"), "无余额")
        self.assertEqual(core.format_value("N/A", "integer"), "N/A")
        self.assertEqual(core.format_value("   ", "number_2"), "")
        self.assertEqual(core.format_value(None, "text"), "")
        self.assertEqual(core.format_value(None, "number_2"), "")
        self.assertEqual(core.format_value(100.0, "text"), "100")
        self.assertEqual(core.format_value(12.3400, "text"), "12.34")
        self.assertEqual(core.format_value(True, "number_2"), "True")

    def test_rmb_upper_financial_boundaries(self) -> None:
        """场景 v3-1a：人民币财务大写 rmb_upper 全边界测试。"""
        cases = [
            (0, "零元整"),
            (0.05, "伍分"),
            (0.50, "伍角整"),
            (10.50, "壹拾元伍角整"),
            (1005.00, "壹仟零伍元整"),
            (100000, "壹拾万元整"),
            (100001, "壹拾万零壹元整"),
            (100000000.01, "壹亿元零壹分"),
            (33037.31, "叁万叁仟零叁拾柒元叁角壹分"),
            (-33037.31, "负叁万叁仟零叁拾柒元叁角壹分"),
            (1231819.36, "壹佰贰拾叁万壹仟捌佰壹拾玖元叁角陆分"),
            ("¥1,000.005", "壹仟元零壹分"),
            ("非数字文本", "非数字文本"),
            (None, ""),
        ]
        for raw, expected in cases:
            with self.subTest(raw=raw):
                self.assertEqual(core.format_value(raw, "rmb_upper"), expected)

    def test_date_cn_and_date_iso_formats(self) -> None:
        """场景 v3-1b：中文日期 date_cn 与标准日期 date_iso 测试（含 Excel 序列号与回退）。"""
        cases = [
            (datetime.datetime(2026, 12, 15, 14, 30, 0), "2026年12月15日", "2026-12-15"),
            (datetime.date(2026, 1, 5), "2026年1月5日", "2026-01-05"),
            ("2026-12-15", "2026年12月15日", "2026-12-15"),
            ("2026/01/05", "2026年1月5日", "2026-01-05"),
            ("20261215", "2026年12月15日", "2026-12-15"),
            (20261215, "2026年12月15日", "2026-12-15"),
            (46371, "2026年12月15日", "2026-12-15"),
            ("非法日期文本", "非法日期文本", "非法日期文本"),
            ("2026-02-30", "2026-02-30", "2026-02-30"),
        ]
        for raw, exp_cn, exp_iso in cases:
            with self.subTest(raw=raw):
                self.assertEqual(core.format_value(raw, "date_cn"), exp_cn)
                self.assertEqual(core.format_value(raw, "date_iso"), exp_iso)

    def test_text_or_wu_format(self) -> None:
        """场景 v3-1c：空值自动填“无” text_or_wu 测试。"""
        self.assertEqual(core.format_value(None, "text_or_wu"), "无")
        self.assertEqual(core.format_value("", "text_or_wu"), "无")
        self.assertEqual(core.format_value("   ", "text_or_wu"), "无")
        self.assertEqual(core.format_value("03006044211", "text_or_wu"), "03006044211")
        self.assertEqual(core.format_value("  正常  ", "text_or_wu"), "正常")


class TestExcelHeaderIntegrity(unittest.TestCase):
    def test_reserved_duplicate_header_names_keep_every_value(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "synthetic.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["name", "name", "name(2)", "name"])
            ws.append(["FIRST", "SECOND", "LITERAL", "THIRD"])
            wb.save(path)
            data = core.load_excel_data(str(path))
            self.assertEqual(data.headers, ["name", "name(3)", "name(2)", "name(4)"])
            self.assertEqual(list(data.rows[0].values.values()), ["FIRST", "SECOND", "LITERAL", "THIRD"])
            self.assertEqual(list(data.rows[0].display_values.values()), ["FIRST", "SECOND", "LITERAL", "THIRD"])

    def test_named_sheet_typo_does_not_silently_use_active_sheet(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "synthetic.xlsx"
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Active"
            ws.append(["name"])
            ws.append(["ACTIVE"])
            second = wb.create_sheet("Other")
            second.append(["name"])
            second.append(["OTHER"])
            wb.save(path)
            self.assertEqual(core.load_excel_data(str(path)).rows[0].values["name"], "ACTIVE")
            self.assertEqual(core.load_excel_data(str(path), sheet_name="Other").rows[0].values["name"], "OTHER")
            with self.assertRaisesRegex(ValueError, "工作表不存在"):
                core.load_excel_data(str(path), sheet_name="Typo")


class TestExcelAndBatchGeneration(unittest.TestCase):
    """场景 3：Excel 隐藏行筛选、勾选行子集、按列分文件夹、重名顺延与非法字符清理。"""

    def setUp(self) -> None:
        self._tmp = tempfile.TemporaryDirectory()
        self.tmp_dir = Path(self._tmp.name)
        self.tpl_path = _create_multi_field_template(self.tmp_dir / "tpl.docx")
        self.xlsx_path = _create_synthetic_excel(self.tmp_dir / "list.xlsx")
        self.slots = core.scan_docx_highlights(str(self.tpl_path))
        self.dataset = core.load_excel_data(str(self.xlsx_path))
        self.mappings = core.auto_map_fields(self.slots, self.dataset)

    def tearDown(self) -> None:
        self._tmp.cleanup()

    def test_excel_hidden_counts_and_auto_map(self) -> None:
        self.assertEqual(len(self.dataset.rows), 5)
        self.assertEqual(self.dataset.visible_count, 3)
        self.assertEqual(self.dataset.hidden_count, 2)
        self.assertEqual([r.hidden for r in self.dataset.rows], [False, False, True, True, False])
        self.assertEqual(len(self.mappings), 5)
        self.assertTrue(all(m.enabled and m.column for m in self.mappings))

    def test_skip_hidden_false_vs_true_and_duplicate_and_illegal_chars(self) -> None:
        out_all = self.tmp_dir / "out_all"
        summary_all = core.batch_generate(
            core.GenerationConfig(
                template_path=str(self.tpl_path),
                excel_path=str(self.xlsx_path),
                output_dir=str(out_all),
                mappings=self.mappings,
                filename_pattern="{索引号}_{单位名称-最新名称}",
                skip_hidden_rows=False,
            )
        )
        self.assertEqual(summary_all.total, 5)
        self.assertEqual(summary_all.succeeded, 5)
        self.assertEqual(summary_all.failed, 0)

        generated_files = sorted(p.name for p in out_all.glob("*.docx"))
        self.assertEqual(len(generated_files), 5)
        # 重名行自动顺延 _2，不互相覆盖
        self.assertIn("IDX-1_甲公司.docx", generated_files)
        self.assertIn("IDX-1_甲公司_2.docx", generated_files)

        # 验证两份重名文件各自保留不同行的数据，且高亮全清
        texts1, hl1 = _inspect_docx_xml(out_all / "IDX-1_甲公司.docx")
        texts2, hl2 = _inspect_docx_xml(out_all / "IDX-1_甲公司_2.docx")
        self.assertEqual(hl1, 0)
        self.assertEqual(hl2, 0)
        self.assertIn("03006044211", texts1["word/document.xml"])
        self.assertIn("1,000.01", texts1["word/document.xml"])
        self.assertIn("0701280000007092000000", texts2["word/document.xml"])
        self.assertIn("33,037.31", texts2["word/document.xml"])

        # 验证非法字符 \/ : * ? " < > | 已从所有文件名中彻底清理
        forbidden = set('\\/:*?"<>|')
        for name in generated_files:
            self.assertFalse(any(ch in forbidden for ch in name), f"文件名包含非法字符: {name}")

        # skip_hidden_rows=True 仅生成 3 个可见行
        out_vis = self.tmp_dir / "out_vis"
        summary_vis = core.batch_generate(
            core.GenerationConfig(
                template_path=str(self.tpl_path),
                excel_path=str(self.xlsx_path),
                output_dir=str(out_vis),
                mappings=self.mappings,
                filename_pattern="{索引号}_{单位名称-最新名称}",
                skip_hidden_rows=True,
            )
        )
        self.assertEqual(summary_vis.total, 3)
        self.assertEqual(summary_vis.succeeded, 3)
        self.assertEqual([item.row_number for item in summary_vis.items], [2, 3, 6])

    def test_selected_row_numbers_subset(self) -> None:
        out_sel = self.tmp_dir / "out_selected"
        summary = core.batch_generate(
            core.GenerationConfig(
                template_path=str(self.tpl_path),
                excel_path=str(self.xlsx_path),
                output_dir=str(out_sel),
                mappings=self.mappings,
                filename_pattern="{索引号}_{行号}",
                skip_hidden_rows=False,
                selected_row_numbers={2, 4},
            )
        )
        self.assertEqual(summary.total, 2)
        self.assertEqual(summary.succeeded, 2)
        self.assertEqual([item.row_number for item in summary.items], [2, 4])

        # 同时启用 skip_hidden_rows=True 时，隐藏的第 4 行应被排除
        out_sel_vis = self.tmp_dir / "out_selected_vis"
        summary_vis = core.batch_generate(
            core.GenerationConfig(
                template_path=str(self.tpl_path),
                excel_path=str(self.xlsx_path),
                output_dir=str(out_sel_vis),
                mappings=self.mappings,
                filename_pattern="{索引号}_{行号}",
                skip_hidden_rows=True,
                selected_row_numbers={2, 4},
            )
        )
        self.assertEqual(summary_vis.total, 1)
        self.assertEqual([item.row_number for item in summary_vis.items], [2])

    def test_group_by_column_creates_sanitized_subfolders(self) -> None:
        out_grp = self.tmp_dir / "out_grouped"
        summary = core.batch_generate(
            core.GenerationConfig(
                template_path=str(self.tpl_path),
                excel_path=str(self.xlsx_path),
                output_dir=str(out_grp),
                mappings=self.mappings,
                filename_pattern="{索引号}_{单位名称-最新名称}",
                group_by_column="分组",
                skip_hidden_rows=False,
            )
        )
        self.assertEqual(summary.total, 5)
        self.assertEqual(summary.succeeded, 5)

        subdirs = sorted(p.name for p in out_grp.iterdir() if p.is_dir())
        self.assertEqual(subdirs, ["华东_区", "华北_区", "华南_区", "未分组"])
        self.assertEqual(
            sorted(p.name for p in (out_grp / "华东_区").glob("*.docx")),
            ["IDX-1_甲公司.docx", "IDX-1_甲公司_2.docx"],
        )
        self.assertEqual(len(list((out_grp / "华南_区").glob("*.docx"))), 1)
        self.assertEqual(len(list((out_grp / "未分组").glob("*.docx"))), 1)
        self.assertEqual(len(list((out_grp / "华北_区").glob("*.docx"))), 1)

    def test_sanitize_path_component_strips_all_invalid_chars(self) -> None:
        cleaned = core.sanitize_path_component('a\\b/c:d*e?f"g<h>i|j. ')
        self.assertEqual(cleaned, "a_b_c_d_e_f_g_h_i_j")
        for bad in '\\/:*?"<>|':
            self.assertNotIn(bad, cleaned)


class TestProfilePersistence(unittest.TestCase):
    """场景 4：配置方案保存、加载与套用测试。"""

    def test_save_load_and_apply_profile(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            tpl_path = _create_multi_field_template(tmp_dir / "tpl.docx")
            slots = core.scan_docx_highlights(str(tpl_path))
            self.assertEqual(len(slots), 5)

            original_mappings = [
                core.FieldMapping(
                    slot_id=0,
                    part_name=slots[0].part_name,
                    location=slots[0].location,
                    original_text=slots[0].original_text,
                    prefix="编号：",
                    suffix="（正式）",
                    column="索引号",
                    fmt="text",
                    enabled=True,
                ),
                core.FieldMapping(
                    slot_id=1,
                    part_name=slots[1].part_name,
                    location=slots[1].location,
                    original_text=slots[1].original_text,
                    prefix="",
                    suffix="",
                    column="单位名称-最新名称",
                    fmt="raw",
                    enabled=False,
                ),
                core.FieldMapping(
                    slot_id=2,
                    part_name=slots[2].part_name,
                    location=slots[2].location,
                    original_text=slots[2].original_text,
                    prefix="ACCT-",
                    suffix="",
                    column="账号",
                    fmt="text",
                    enabled=True,
                ),
                core.FieldMapping(
                    slot_id=3,
                    part_name=slots[3].part_name,
                    location=slots[3].location,
                    original_text=slots[3].original_text,
                    prefix="RMB ",
                    suffix=" 元",
                    column="余额",
                    fmt="number_2",
                    enabled=True,
                ),
                core.FieldMapping(
                    slot_id=4,
                    part_name=slots[4].part_name,
                    location=slots[4].location,
                    original_text=slots[4].original_text,
                    prefix="[页眉]",
                    suffix="",
                    column="不存在的列",
                    fmt="integer",
                    enabled=True,
                ),
            ]
            options = {
                "sheet_name": "清单",
                "header_row": 1,
                "filename_pattern": "{索引号}_{单位名称-最新名称}",
                "group_by_column": "分组",
                "skip_hidden_rows": True,
            }

            profile_path = tmp_dir / "profiles" / "bank_confirm.json"
            core.save_profile(str(profile_path), original_mappings, options=options)
            self.assertTrue(profile_path.is_file())

            loaded = core.load_profile(str(profile_path))
            self.assertEqual(loaded["version"], 2)
            self.assertEqual(loaded["options"], options)
            self.assertEqual(len(loaded["mappings"]), 5)
            self.assertEqual(loaded["text_rules"], [])

            headers = ["索引号", "单位名称-最新名称", "账号", "余额", "分组"]
            applied = core.apply_profile_to_slots(slots, loaded["mappings"], headers)
            self.assertEqual(len(applied), 5)

            # 槽位 0：前缀、后缀、列名、格式与启用状态精准还原
            self.assertEqual(applied[0].prefix, "编号：")
            self.assertEqual(applied[0].suffix, "（正式）")
            self.assertEqual(applied[0].column, "索引号")
            self.assertEqual(applied[0].fmt, "text")
            self.assertTrue(applied[0].enabled)

            # 槽位 1：enabled=False 原样保留
            self.assertEqual(applied[1].column, "单位名称-最新名称")
            self.assertEqual(applied[1].fmt, "raw")
            self.assertFalse(applied[1].enabled)

            # 槽位 2 & 3：前缀、后缀、格式还原
            self.assertEqual(applied[2].prefix, "ACCT-")
            self.assertEqual(applied[2].column, "账号")
            self.assertTrue(applied[2].enabled)

            self.assertEqual(applied[3].prefix, "RMB ")
            self.assertEqual(applied[3].suffix, " 元")
            self.assertEqual(applied[3].column, "余额")
            self.assertEqual(applied[3].fmt, "number_2")
            self.assertTrue(applied[3].enabled)

            # 槽位 4：配置中的列名不在当前表头时，列清空且自动禁用
            self.assertEqual(applied[4].prefix, "[页眉]")
            self.assertEqual(applied[4].column, "")
            self.assertEqual(applied[4].fmt, "integer")
            self.assertFalse(applied[4].enabled)

    def test_v2_profile_with_text_rules_roundtrip(self) -> None:
        """v2 含 text_rules 的配置方案保存、加载与套用（含命中刷新与缺失列禁用）。"""
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            tpl_path = _create_multi_field_template(tmp_dir / "tpl.docx")

            rules = [
                core.TextReplaceRule(
                    find_text="IDX-1",
                    column="索引号",
                    fmt="text",
                    prefix="No.",
                    suffix="-OK",
                    enabled=True,
                    source="sample",
                ),
                core.TextReplaceRule(
                    find_text="1,000.01",
                    column="余额",
                    fmt="number_2",
                    prefix="￥",
                    suffix="元",
                    enabled=True,
                    source="manual",
                ),
                core.TextReplaceRule(
                    find_text="甲公司",
                    column="单位名称-最新名称",
                    fmt="raw",
                    enabled=False,
                    source="placeholder",
                ),
                core.TextReplaceRule(
                    find_text="03006044211",
                    column="不存在列",
                    fmt="text",
                    enabled=True,
                    source="manual",
                ),
            ]
            options = {
                "detect_mode": "sample",
                "sample_row_number": 2,
                "filename_pattern": "{索引号}_{单位名称-最新名称}",
            }
            profile_path = tmp_dir / "v2_profile.json"
            core.save_profile(str(profile_path), [], options=options, text_rules=rules)

            loaded = core.load_profile(str(profile_path))
            self.assertEqual(loaded["version"], 2)
            self.assertEqual(loaded["options"], options)
            self.assertEqual(loaded["mappings"], [])
            self.assertEqual(len(loaded["text_rules"]), 4)

            headers = ["索引号", "单位名称-最新名称", "账号", "余额", "分组"]
            applied = core.apply_profile_to_text_rules(
                loaded["text_rules"], headers, docx_path=str(tpl_path)
            )
            self.assertEqual(len(applied), 4)

            # 规则 0：正文 + 页眉共命中 2 处，前缀/后缀/来源完整还原
            self.assertEqual(applied[0].find_text, "IDX-1")
            self.assertEqual(applied[0].column, "索引号")
            self.assertEqual(applied[0].prefix, "No.")
            self.assertEqual(applied[0].suffix, "-OK")
            self.assertEqual(applied[0].source, "sample")
            self.assertTrue(applied[0].enabled)
            self.assertEqual(applied[0].match_count, 2)
            self.assertEqual(applied[0].locations, ["正文 第1段", "页眉1 第1段"])

            # 规则 1：金额格式与前后缀完整还原
            self.assertEqual(applied[1].column, "余额")
            self.assertEqual(applied[1].fmt, "number_2")
            self.assertEqual(applied[1].prefix, "￥")
            self.assertEqual(applied[1].suffix, "元")
            self.assertEqual(applied[1].source, "manual")
            self.assertTrue(applied[1].enabled)
            self.assertEqual(applied[1].match_count, 1)

            # 规则 2：enabled=False 原样保留
            self.assertEqual(applied[2].column, "单位名称-最新名称")
            self.assertEqual(applied[2].fmt, "raw")
            self.assertEqual(applied[2].source, "placeholder")
            self.assertFalse(applied[2].enabled)
            self.assertEqual(applied[2].match_count, 1)

            # 规则 3：缺失列清空并自动禁用，但仍刷新命中统计
            self.assertEqual(applied[3].column, "")
            self.assertFalse(applied[3].enabled)
            self.assertEqual(applied[3].match_count, 1)

    def test_v1_profile_backward_compatibility(self) -> None:
        """手工构造的 v1 格式 JSON（无 text_rules 键）可被 load_profile 无缝加载。"""
        with tempfile.TemporaryDirectory() as tmp:
            v1_path = Path(tmp) / "legacy_v1.json"
            v1_payload = {
                "version": 1,
                "options": {
                    "sheet_name": "清单",
                    "filename_pattern": "{索引号}",
                    "skip_hidden_rows": True,
                },
                "mappings": [
                    {
                        "slot_id": 0,
                        "part_name": "word/document.xml",
                        "location": "正文 第1段",
                        "original_text": "函证索引号：IDX-1",
                        "prefix": "函证索引号：",
                        "suffix": "",
                        "column": "索引号",
                        "fmt": "text",
                        "enabled": True,
                    }
                ],
            }
            v1_path.write_text(
                json.dumps(v1_payload, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )

            loaded = core.load_profile(str(v1_path))
            self.assertEqual(loaded["version"], 1)
            self.assertEqual(loaded["options"]["filename_pattern"], "{索引号}")
            self.assertEqual(len(loaded["mappings"]), 1)
            self.assertEqual(loaded["mappings"][0].column, "索引号")
            self.assertEqual(loaded["text_rules"], [])


class TestPlaceholderAndCrossRunReplacement(unittest.TestCase):
    """场景 v2-2：跨 <w:r> 拆分普通文本与 {{占位符}} 自动识别替换、样式保留及链式替换防护。"""

    def test_placeholder_cross_run_auto_detect_and_style_preservation(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            xlsx_path = _create_synthetic_excel(tmp_dir / "list.xlsx")
            dataset = core.load_excel_data(str(xlsx_path))

            # 无高亮模板：包含 3 段跨 run 的 {{单位名称}}、加粗跨 run 普通文本、{{余额}} 及页眉 {{索引号}}
            document_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}">
  <w:body>
    <w:p>
      <w:r><w:t>致：</w:t></w:r>
      <w:r><w:rPr><w:b/></w:rPr><w:t>{{{{</w:t></w:r>
      <w:r><w:t>单位</w:t></w:r>
      <w:r><w:t>名称}}}}</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:rPr><w:b/><w:sz w:val="28"/></w:rPr><w:t>原样</w:t></w:r>
      <w:r><w:t>账号</w:t></w:r>
      <w:r><w:t> 余额：</w:t></w:r>
      <w:r><w:t>{{{{余额}}}}</w:t></w:r>
    </w:p>
  </w:body>
</w:document>
"""
            header1_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="{W_NS}">
  <w:p>
    <w:r><w:t>编号：</w:t></w:r>
    <w:r><w:t>{{{{索</w:t></w:r>
    <w:r><w:t>引号}}}}</w:t></w:r>
  </w:p>
</w:hdr>
"""
            tpl_path = _create_synthetic_docx(
                tmp_dir / "placeholder_tpl.docx",
                document_xml=document_xml,
                header1_xml=header1_xml,
            )

            detected = core.auto_detect_template(str(tpl_path), dataset, mode="auto")
            self.assertEqual(detected.resolved_mode, "placeholder")
            self.assertEqual(len(detected.text_rules), 3)

            rule_by_token = {r.find_text: r for r in detected.text_rules}
            self.assertEqual(rule_by_token["{{单位名称}}"].column, "单位名称-最新名称")
            self.assertEqual(rule_by_token["{{单位名称}}"].fmt, "text")
            self.assertEqual(rule_by_token["{{余额}}"].column, "余额")
            self.assertEqual(rule_by_token["{{余额}}"].fmt, "number_2")
            self.assertEqual(rule_by_token["{{索引号}}"].column, "索引号")
            self.assertEqual(rule_by_token["{{索引号}}"].locations, ["页眉1 第1段"])

            # 叠加一条针对加粗跨 run 普通文本 "原样账号" 的替换规则
            all_rules = list(detected.text_rules) + [
                core.TextReplaceRule(
                    find_text="原样账号",
                    column="账号",
                    fmt="text",
                    enabled=True,
                    source="manual",
                )
            ]

            out_path = tmp_dir / "out.docx"
            tpl_bytes = core.read_template_bytes_map(str(tpl_path))
            replaced, _ = core.generate_single_docx(
                template_bytes_map=tpl_bytes,
                out_path=str(out_path),
                row=dataset.rows[0],
                text_rules=all_rules,
            )
            self.assertEqual(replaced, 4)

            texts, _ = _inspect_docx_xml(out_path)
            self.assertNotIn("{{", texts["word/document.xml"])
            self.assertNotIn("}}", texts["word/document.xml"])
            self.assertNotIn("{{", texts["word/header1.xml"])
            self.assertNotIn("}}", texts["word/header1.xml"])

            body_paras = _extract_paragraphs(out_path, "word/document.xml")
            header_paras = _extract_paragraphs(out_path, "word/header1.xml")
            self.assertEqual(body_paras[0], "致：甲公司")
            self.assertEqual(body_paras[1], "03006044211 余额：1,000.01")
            self.assertEqual(header_paras[0], "编号：IDX-1")

            # 验证起始 run 的加粗与字号样式均完整保留
            with zipfile.ZipFile(out_path, "r") as zin:
                doc_root = ET.fromstring(zin.read("word/document.xml"))
            p_elems = doc_root.xpath(".//w:body/w:p", namespaces=NS)

            # 第 1 段第 2 个 run 承接 "甲公司"，保留 <w:b/>
            p1_runs = p_elems[0].findall(f"{{{W_NS}}}r")
            self.assertEqual(core._run_text(p1_runs[1]), "甲公司")
            self.assertIsNotNone(p1_runs[1].find(f"{{{W_NS}}}rPr/{{{W_NS}}}b"))
            self.assertEqual(core._run_text(p1_runs[2]), "")
            self.assertEqual(core._run_text(p1_runs[3]), "")

            # 第 2 段第 1 个 run 承接 "03006044211"，保留 <w:b/> 和 <w:sz w:val="28"/>
            p2_runs = p_elems[1].findall(f"{{{W_NS}}}r")
            self.assertEqual(core._run_text(p2_runs[0]), "03006044211")
            self.assertIsNotNone(p2_runs[0].find(f"{{{W_NS}}}rPr/{{{W_NS}}}b"))
            sz_el = p2_runs[0].find(f"{{{W_NS}}}rPr/{{{W_NS}}}sz")
            self.assertIsNotNone(sz_el)
            self.assertEqual(sz_el.get(f"{{{W_NS}}}val"), "28")

    def test_single_pass_non_overlapping_prevents_chained_replacement(self) -> None:
        """单遍非重叠替换：规则 A 替换出的结果不会被规则 B 二次误替换，且遵循最长优先。"""
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            document_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}">
  <w:body>
    <w:p>
      <w:r><w:t>链式测试：ALPHA 与 BETA；最长优先：AB_LONG 与 AB</w:t></w:r>
    </w:p>
  </w:body>
</w:document>
"""
            tpl_path = _create_synthetic_docx(tmp_dir / "chain.docx", document_xml)
            row = core.ExcelRow(
                row_number=2,
                hidden=False,
                values={
                    "列A": "BETA",
                    "列B": "GAMMA",
                    "列长": "LONG_OK",
                    "列短": "SHORT_OK",
                },
                display_values={
                    "列A": "BETA",
                    "列B": "GAMMA",
                    "列长": "LONG_OK",
                    "列短": "SHORT_OK",
                },
            )
            rules = [
                core.TextReplaceRule(find_text="ALPHA", column="列A", enabled=True, source="manual"),
                core.TextReplaceRule(find_text="BETA", column="列B", enabled=True, source="manual"),
                core.TextReplaceRule(find_text="AB", column="列短", enabled=True, source="manual"),
                core.TextReplaceRule(find_text="AB_LONG", column="列长", enabled=True, source="manual"),
            ]

            out_path = tmp_dir / "chain_out.docx"
            tpl_bytes = core.read_template_bytes_map(str(tpl_path))
            replaced, _ = core.generate_single_docx(
                template_bytes_map=tpl_bytes,
                out_path=str(out_path),
                row=row,
                text_rules=rules,
            )
            self.assertEqual(replaced, 4)

            paras = _extract_paragraphs(out_path)
            self.assertEqual(
                paras[0],
                "链式测试：BETA 与 GAMMA；最长优先：LONG_OK 与 SHORT_OK",
            )


class TestManualRulesAndHybridOverlay(unittest.TestCase):
    """场景 v2-3：手动指定替换规则（独立模式 & 与黄色高亮自动识别叠加兜底）及辅助查询函数。"""

    def test_manual_mode_standalone_snippets_and_match_counts(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            xlsx_path = _create_synthetic_excel(tmp_dir / "list.xlsx")
            dataset = core.load_excel_data(str(xlsx_path))

            document_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}">
  <w:body>
    <w:p><w:r><w:t>函证索引号：MANUAL-IDX</w:t></w:r></w:p>
    <w:p><w:r><w:t>收件客户：MANUAL-CORP，金额：MANUAL-BAL 元</w:t></w:r></w:p>
  </w:body>
</w:document>
"""
            header1_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="{W_NS}">
  <w:p><w:r><w:t>页眉索引：MANUAL-IDX</w:t></w:r></w:p>
</w:hdr>
"""
            tpl_path = _create_synthetic_docx(
                tmp_dir / "manual_tpl.docx",
                document_xml=document_xml,
                header1_xml=header1_xml,
            )

            # mode="manual" 返回空自动结果
            det = core.auto_detect_template(str(tpl_path), dataset, mode="manual")
            self.assertEqual(det.resolved_mode, "manual")
            self.assertEqual(det.mappings, [])
            self.assertEqual(det.text_rules, [])

            # extract_template_text_snippets 提取完整段落及冒号后值
            snippets = core.extract_template_text_snippets(str(tpl_path))
            snippet_texts = [text for _loc, text in snippets]
            self.assertIn("函证索引号：MANUAL-IDX", snippet_texts)
            self.assertIn("MANUAL-IDX", snippet_texts)
            self.assertIn("页眉索引：MANUAL-IDX", snippet_texts)

            rules = [
                core.TextReplaceRule(
                    find_text="MANUAL-IDX", column="索引号", fmt="text", source="manual"
                ),
                core.TextReplaceRule(
                    find_text="MANUAL-CORP",
                    column="单位名称-最新名称",
                    fmt="text",
                    source="manual",
                ),
                core.TextReplaceRule(
                    find_text="MANUAL-BAL", column="余额", fmt="number_2", source="manual"
                ),
                core.TextReplaceRule(
                    find_text="NOT-FOUND-TOKEN", column="分组", fmt="text", source="manual"
                ),
            ]
            core.count_text_rule_matches(str(tpl_path), rules)
            self.assertEqual(rules[0].match_count, 2)
            self.assertEqual(rules[0].locations, ["正文 第1段", "页眉1 第1段"])
            self.assertEqual(rules[1].match_count, 1)
            self.assertEqual(rules[1].locations, ["正文 第2段"])
            self.assertEqual(rules[2].match_count, 1)
            self.assertEqual(rules[3].match_count, 0)
            self.assertEqual(rules[3].locations, [])

            out_dir = tmp_dir / "out_manual"
            summary = core.batch_generate(
                core.GenerationConfig(
                    template_path=str(tpl_path),
                    excel_path=str(xlsx_path),
                    output_dir=str(out_dir),
                    text_rules=rules,
                    filename_pattern="{索引号}_{行号}",
                    skip_hidden_rows=True,
                )
            )
            self.assertEqual(summary.total, 3)
            self.assertEqual(summary.succeeded, 3)

            doc_row2 = out_dir / "IDX-1_2.docx"
            paras = _extract_paragraphs(doc_row2, "word/document.xml")
            hdr_paras = _extract_paragraphs(doc_row2, "word/header1.xml")
            self.assertEqual(paras[0], "函证索引号：IDX-1")
            self.assertEqual(paras[1], "收件客户：甲公司，金额：1,000.01 元")
            self.assertEqual(hdr_paras[0], "页眉索引：IDX-1")

    def test_hybrid_highlight_mappings_with_manual_rule_overlay(self) -> None:
        """已有黄色高亮 mappings 的模板上叠加 1 条手动 TextReplaceRule 替换未涂黄文字，同时生效。"""
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            xlsx_path = _create_synthetic_excel(tmp_dir / "list.xlsx")
            dataset = core.load_excel_data(str(xlsx_path))

            document_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}">
  <w:body>
    <w:p>
      <w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>函证索引号：IDX-1</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>甲公司</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>所属区域（未涂黄）：UNHIGHLIGHTED_GROUP</w:t></w:r>
    </w:p>
  </w:body>
</w:document>
"""
            tpl_path = _create_synthetic_docx(tmp_dir / "hybrid.docx", document_xml)
            det = core.auto_detect_template(str(tpl_path), dataset, mode="auto")
            self.assertEqual(det.resolved_mode, "highlight")
            self.assertEqual(len(det.mappings), 2)

            extra_manual_rule = core.TextReplaceRule(
                find_text="UNHIGHLIGHTED_GROUP",
                column="分组",
                fmt="text",
                enabled=True,
                source="manual",
            )
            core.count_text_rule_matches(str(tpl_path), [extra_manual_rule])
            self.assertEqual(extra_manual_rule.match_count, 1)

            out_dir = tmp_dir / "out_hybrid"
            summary = core.batch_generate(
                core.GenerationConfig(
                    template_path=str(tpl_path),
                    excel_path=str(xlsx_path),
                    output_dir=str(out_dir),
                    mappings=det.mappings,
                    text_rules=[extra_manual_rule],
                    filename_pattern="{索引号}_{行号}",
                    selected_row_numbers={2, 6},
                )
            )
            self.assertEqual(summary.total, 2)
            self.assertEqual(summary.succeeded, 2)

            doc_row2 = Path(summary.items[0].output_path)
            doc_row6 = Path(summary.items[1].output_path)

            _, hl2 = _inspect_docx_xml(doc_row2)
            _, hl6 = _inspect_docx_xml(doc_row6)
            self.assertEqual(hl2, 0)
            self.assertEqual(hl6, 0)

            self.assertEqual(
                _extract_paragraphs(doc_row2),
                ["函证索引号：IDX-1", "甲公司", "所属区域（未涂黄）：华东/区"],
            )
            self.assertEqual(
                _extract_paragraphs(doc_row6),
                [
                    '函证索引号：IDX/5:a*b?c"d<e>f|g',
                    "丁公司",
                    "所属区域（未涂黄）：华北:区",
                ],
            )


class TestCliEndToEnd(unittest.TestCase):
    """场景 6：CLI 端到端参数与产物验证。"""

    def test_cli_inspect_save_profile_load_profile_skip_hidden_group_by(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            tpl_path = _create_multi_field_template(tmp_dir / "tpl.docx")
            xlsx_path = _create_synthetic_excel(tmp_dir / "list.xlsx")
            profile_path = tmp_dir / "saved_profile.json"
            inspect_out = tmp_dir / "inspect_out"
            run_out = tmp_dir / "run_out"

            # 1) --inspect + --save-profile：预览不生成文档，但正确写出配置方案
            buf1 = io.StringIO()
            with contextlib.redirect_stdout(buf1):
                rc1 = cli.main(
                    [
                        "-t",
                        str(tpl_path),
                        "-e",
                        str(xlsx_path),
                        "-o",
                        str(inspect_out),
                        "--inspect",
                        "--save-profile",
                        str(profile_path),
                    ]
                )
            self.assertEqual(rc1, 0)
            self.assertTrue(profile_path.is_file())
            self.assertFalse(inspect_out.exists())
            self.assertIn("黄色高亮槽位映射（5 处）：", buf1.getvalue())
            self.assertIn("已保存配置方案", buf1.getvalue())

            # 给已保存的配置方案第 1 个槽位加上自定义后缀，用于验证 --profile 生效
            prof_data = json.loads(profile_path.read_text(encoding="utf-8"))
            prof_data["mappings"][0]["suffix"] = "-已校验"
            profile_path.write_text(
                json.dumps(prof_data, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )

            # 2) --profile + --skip-hidden + --group-by：执行实际批量生成
            buf2 = io.StringIO()
            with contextlib.redirect_stdout(buf2):
                rc2 = cli.main(
                    [
                        "-t",
                        str(tpl_path),
                        "-e",
                        str(xlsx_path),
                        "-o",
                        str(run_out),
                        "--profile",
                        str(profile_path),
                        "--skip-hidden",
                        "--group-by",
                        "分组",
                    ]
                )
            self.assertEqual(rc2, 0)
            self.assertIn("总计 3 份，成功 3 份，失败 0 份", buf2.getvalue())

            # 仅可见行（3 份）生成在两个可见分组目录中
            subdirs = sorted(p.name for p in run_out.iterdir() if p.is_dir())
            self.assertEqual(subdirs, ["华东_区", "华北_区"])

            all_generated = list(run_out.rglob("*.docx"))
            self.assertEqual(len(all_generated), 3)

            for doc_file in all_generated:
                texts, hl_count = _inspect_docx_xml(doc_file)
                self.assertEqual(hl_count, 0)
                self.assertIn("-已校验", texts["word/document.xml"])

    def test_cli_mode_sample_with_sample_row_and_profile_reuse(self) -> None:
        """场景 v2-5a：CLI --mode sample + --sample-row + --save-profile 与 --profile 复用。"""
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            xlsx_path = _create_synthetic_excel(tmp_dir / "list.xlsx")

            # 无高亮模板内容对应清单第 3 行数据
            document_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}">
  <w:body>
    <w:p><w:r><w:t>索引：IDX-1</w:t></w:r></w:p>
    <w:p><w:r><w:t>客户：甲公司</w:t></w:r></w:p>
    <w:p><w:r><w:t>账号：0701280000007092000000</w:t></w:r></w:p>
    <w:p><w:r><w:t>余额：33,037.31</w:t></w:r></w:p>
  </w:body>
</w:document>
"""
            tpl_path = _create_synthetic_docx(tmp_dir / "sample_row3.docx", document_xml)
            out_dir = tmp_dir / "out_sample"
            out_reuse = tmp_dir / "out_sample_reuse"
            profile_path = tmp_dir / "sample_profile.json"

            buf1 = io.StringIO()
            with contextlib.redirect_stdout(buf1):
                rc1 = cli.main(
                    [
                        "-t",
                        str(tpl_path),
                        "-e",
                        str(xlsx_path),
                        "-o",
                        str(out_dir),
                        "--mode",
                        "sample",
                        "--sample-row",
                        "3",
                        "--filename-pattern",
                        "{索引号}_{行号}",
                        "--save-profile",
                        str(profile_path),
                    ]
                )
            self.assertEqual(rc1, 0)
            self.assertTrue(profile_path.is_file())
            self.assertIn("总计 5 份，成功 5 份，失败 0 份", buf1.getvalue())

            prof_json = json.loads(profile_path.read_text(encoding="utf-8"))
            self.assertEqual(prof_json["version"], 2)
            self.assertEqual(prof_json["options"]["detect_mode"], "sample")
            self.assertEqual(prof_json["options"]["sample_row_number"], 3)
            self.assertEqual(len(prof_json["text_rules"]), 4)

            # 验证第 2 行产物：前导零账号与 ROUND_HALF_UP 金额准确替换
            row2_paras = _extract_paragraphs(out_dir / "IDX-1_2.docx")
            self.assertEqual(
                row2_paras,
                ["索引：IDX-1", "客户：甲公司", "账号：03006044211", "余额：1,000.01"],
            )

            # 复用保存的 sample 配置方案 + --skip-hidden
            buf2 = io.StringIO()
            with contextlib.redirect_stdout(buf2):
                rc2 = cli.main(
                    [
                        "-t",
                        str(tpl_path),
                        "-e",
                        str(xlsx_path),
                        "-o",
                        str(out_reuse),
                        "--profile",
                        str(profile_path),
                        "--skip-hidden",
                    ]
                )
            self.assertEqual(rc2, 0)
            self.assertIn("总计 3 份，成功 3 份，失败 0 份", buf2.getvalue())
            self.assertEqual(len(list(out_reuse.glob("*.docx"))), 3)
            self.assertEqual(
                _extract_paragraphs(out_reuse / "IDX-1_2.docx"),
                ["索引：IDX-1", "客户：甲公司", "账号：03006044211", "余额：1,000.01"],
            )

    def test_cli_mode_manual_with_rules_save_and_reuse_profile(self) -> None:
        """场景 v2-5b：CLI --mode manual + --rule '原文=列名:number_2' + --save-profile 与 --profile 复用。"""
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            xlsx_path = _create_synthetic_excel(tmp_dir / "list.xlsx")

            document_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}">
  <w:body>
    <w:p><w:r><w:t>单位：__CORP__</w:t></w:r></w:p>
    <w:p><w:r><w:t>账号：__ACCT__，期末余额：__AMT__</w:t></w:r></w:p>
  </w:body>
</w:document>
"""
            tpl_path = _create_synthetic_docx(tmp_dir / "manual_cli.docx", document_xml)
            out_manual = tmp_dir / "out_manual"
            out_reuse = tmp_dir / "out_manual_reuse"
            profile_path = tmp_dir / "manual_profile.json"

            buf1 = io.StringIO()
            with contextlib.redirect_stdout(buf1):
                rc1 = cli.main(
                    [
                        "-t",
                        str(tpl_path),
                        "-e",
                        str(xlsx_path),
                        "-o",
                        str(out_manual),
                        "--mode",
                        "manual",
                        "--rule",
                        "__CORP__=单位名称-最新名称",
                        "--rule",
                        "__ACCT__=账号:text",
                        "--rule",
                        "__AMT__=余额:number_2",
                        "--filename-pattern",
                        "M_{行号}",
                        "--save-profile",
                        str(profile_path),
                    ]
                )
            self.assertEqual(rc1, 0)
            self.assertTrue(profile_path.is_file())
            self.assertIn("总计 5 份，成功 5 份，失败 0 份", buf1.getvalue())

            prof = core.load_profile(str(profile_path))
            self.assertEqual(prof["version"], 2)
            self.assertEqual(prof["options"]["detect_mode"], "manual")
            self.assertEqual(len(prof["text_rules"]), 3)
            amt_rule = next(r for r in prof["text_rules"] if r.find_text == "__AMT__")
            self.assertEqual(amt_rule.column, "余额")
            self.assertEqual(amt_rule.fmt, "number_2")
            self.assertEqual(amt_rule.source, "manual")

            self.assertEqual(
                _extract_paragraphs(out_manual / "M_2.docx"),
                ["单位：甲公司", "账号：03006044211，期末余额：1,000.01"],
            )
            self.assertEqual(
                _extract_paragraphs(out_manual / "M_3.docx"),
                ["单位：甲公司", "账号：0701280000007092000000，期末余额：33,037.31"],
            )

            # 复用 --profile 生成仅可见行（3 份）
            buf2 = io.StringIO()
            with contextlib.redirect_stdout(buf2):
                rc2 = cli.main(
                    [
                        "-t",
                        str(tpl_path),
                        "-e",
                        str(xlsx_path),
                        "-o",
                        str(out_reuse),
                        "--profile",
                        str(profile_path),
                        "--skip-hidden",
                    ]
                )
            self.assertEqual(rc2, 0)
            self.assertIn("总计 3 份，成功 3 份，失败 0 份", buf2.getvalue())
            self.assertEqual(sorted(p.name for p in out_reuse.glob("*.docx")), ["M_2.docx", "M_3.docx", "M_6.docx"])
            self.assertEqual(
                _extract_paragraphs(out_reuse / "M_6.docx"),
                ["单位：丁公司", "账号：000789，期末余额：88.88"],
            )

    def test_cli_v3_merge_by_merge_print_ledger_rmb_upper_and_profile_reuse(self) -> None:
        """场景 v3-5b：CLI --merge-by / --merge-print / --export-ledger / --rule ':rmb_upper' 与 --profile 复用。"""
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            tpl_path = _create_one_to_many_template(tmp_dir / "v3_tpl.docx")
            xlsx_path = _create_synthetic_excel(tmp_dir / "list.xlsx")
            out_dir = tmp_dir / "out_v3"
            out_reuse = tmp_dir / "out_v3_reuse"
            profile_path = tmp_dir / "v3_profile.json"

            buf1 = io.StringIO()
            with contextlib.redirect_stdout(buf1):
                rc1 = cli.main(
                    [
                        "-t",
                        str(tpl_path),
                        "-e",
                        str(xlsx_path),
                        "-o",
                        str(out_dir),
                        "--merge-by",
                        "单位名称-最新名称",
                        "--merge-print",
                        "--export-ledger",
                        "--rule",
                        "__RMB_UPPER__=余额:rmb_upper",
                        "--filename-pattern",
                        "{单位名称-最新名称}",
                        "--skip-hidden",
                        "--save-profile",
                        str(profile_path),
                    ]
                )
            self.assertEqual(rc1, 0)
            self.assertIn("总计 2 份，成功 2 份，失败 0 份", buf1.getvalue())
            self.assertTrue(profile_path.is_file())

            # 检查合并打印总档与发函控制清单产物
            merged_print = out_dir / "全部合并打印版.docx"
            ledger_file = out_dir / "发函控制清单.xlsx"
            self.assertTrue(merged_print.is_file())
            self.assertTrue(ledger_file.is_file())

            # 检查甲公司一对多合并 2 条账户，且 __RMB_UPPER__ 已转成人民币财务大写
            jia_doc = out_dir / "甲公司.docx"
            self.assertTrue(jia_doc.is_file())
            texts, hl_cnt = _inspect_docx_xml(jia_doc)
            self.assertEqual(hl_cnt, 0)
            self.assertIn("03006044211", texts["word/document.xml"])
            self.assertIn("0701280000007092000000", texts["word/document.xml"])
            self.assertIn("壹仟元零壹分", texts["word/document.xml"])
            self.assertIn("叁万叁仟零叁拾柒元叁角壹分", texts["word/document.xml"])

            # 用 python-docx 验证合并打印总档结构与分页符数量（2 份 -> 1 个分页符）
            opened = docx.Document(str(merged_print))
            self.assertGreaterEqual(len(opened.tables), 4)
            with zipfile.ZipFile(merged_print, "r") as zin:
                m_root = ET.fromstring(zin.read("word/document.xml"))
            page_breaks = m_root.xpath(".//w:br[@w:type='page']", namespaces=NS)
            self.assertEqual(len(page_breaks), 1)
            body_children = list(m_root.find(f"{{{W_NS}}}body"))
            self.assertEqual(body_children[-1].tag, f"{{{W_NS}}}sectPr")

            # 验证保存的 profile 包含 v3 选项，并通过 --profile 一键复用（无需再传 --merge-by/--merge-print/--export-ledger）
            prof_data = json.loads(profile_path.read_text(encoding="utf-8"))
            self.assertEqual(prof_data["options"]["merge_group_columns"], ["单位名称-最新名称"])
            self.assertTrue(prof_data["options"]["export_merged_print_docx"])
            self.assertTrue(prof_data["options"]["export_ledger"])
            self.assertTrue(
                any(
                    r["find_text"] == "__RMB_UPPER__" and r["fmt"] == "rmb_upper"
                    for r in prof_data["text_rules"]
                )
            )

            buf2 = io.StringIO()
            with contextlib.redirect_stdout(buf2):
                rc2 = cli.main(
                    [
                        "-t",
                        str(tpl_path),
                        "-e",
                        str(xlsx_path),
                        "-o",
                        str(out_reuse),
                        "--profile",
                        str(profile_path),
                    ]
                )
            self.assertEqual(rc2, 0)
            self.assertIn("总计 2 份，成功 2 份，失败 0 份", buf2.getvalue())
            self.assertTrue((out_reuse / "全部合并打印版.docx").is_file())
            self.assertTrue((out_reuse / "发函控制清单.xlsx").is_file())
            reuse_texts, _ = _inspect_docx_xml(out_reuse / "甲公司.docx")
            self.assertIn("壹仟元零壹分", reuse_texts["word/document.xml"])
            self.assertIn("叁万叁仟零叁拾柒元叁角壹分", reuse_texts["word/document.xml"])


def _create_one_to_many_template(docx_path: Path) -> Path:
    """构造含单列外框布局表 + 多列明细表 + <w:sectPr> 的合成一对多模板。"""
    document_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}">
  <w:body>
    <w:p>
      <w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>函证索引号：IDX-1</w:t></w:r>
    </w:p>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>收件信息（单列外框表，不应被克隆）</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>甲公司</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>账号</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>余额</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>大写金额</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>03006044211</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>1,000.01</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>__RMB_UPPER__</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
    </w:sectPr>
  </w:body>
</w:document>
"""
    return _create_synthetic_docx(docx_path, document_xml=document_xml)


class TestOneToManyTableCloning(unittest.TestCase):
    """场景 v3-2a：合成模板一对多多行表格克隆测试（单列外框表不克隆，多列明细行克隆）。"""

    def test_synthetic_multi_col_cloned_single_col_preserved(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            tpl_path = _create_one_to_many_template(tmp_dir / "merge_tpl.docx")
            xlsx_path = _create_synthetic_excel(tmp_dir / "list.xlsx")
            dataset = core.load_excel_data(str(xlsx_path))
            det = core.auto_detect_template(str(tpl_path), dataset, mode="auto")
            self.assertEqual(det.resolved_mode, "highlight")

            rmb_rule = core.TextReplaceRule(
                find_text="__RMB_UPPER__",
                column="余额",
                fmt="rmb_upper",
                enabled=True,
                source="manual",
            )

            out_dir = tmp_dir / "out_merged"
            summary = core.batch_generate(
                core.GenerationConfig(
                    template_path=str(tpl_path),
                    excel_path=str(xlsx_path),
                    output_dir=str(out_dir),
                    mappings=det.mappings,
                    text_rules=[rmb_rule],
                    filename_pattern="{单位名称-最新名称}",
                    merge_group_columns=["单位名称-最新名称"],
                    skip_hidden_rows=True,
                )
            )
            self.assertEqual(summary.total, 2)
            self.assertEqual(summary.succeeded, 2)

            jia_item = next(it for it in summary.items if "甲公司" in it.output_path)
            ding_item = next(it for it in summary.items if "丁公司" in it.output_path)
            self.assertEqual(jia_item.merged_count, 2)
            self.assertEqual(jia_item.row_numbers, [2, 3])
            self.assertEqual(ding_item.merged_count, 1)
            self.assertEqual(ding_item.row_numbers, [6])

            # 检查甲公司：单列表保持 2 行，多列明细表扩展为 3 行（1 表头 + 2 明细）
            _, hl_cnt = _inspect_docx_xml(Path(jia_item.output_path))
            self.assertEqual(hl_cnt, 0)
            with zipfile.ZipFile(jia_item.output_path, "r") as zin:
                root = ET.fromstring(zin.read("word/document.xml"))
            tables = root.xpath(".//w:body/w:tbl", namespaces=NS)
            self.assertEqual(len(tables), 2)
            self.assertEqual(len(tables[0].findall(f"{{{W_NS}}}tr")), 2)

            detail_trs = tables[1].findall(f"{{{W_NS}}}tr")
            self.assertEqual(len(detail_trs), 3)

            row1_cells = [
                "".join(t.text or "" for t in tc.xpath(".//w:t", namespaces=NS))
                for tc in detail_trs[1].findall(f"{{{W_NS}}}tc")
            ]
            row2_cells = [
                "".join(t.text or "" for t in tc.xpath(".//w:t", namespaces=NS))
                for tc in detail_trs[2].findall(f"{{{W_NS}}}tc")
            ]
            self.assertEqual(row1_cells, ["03006044211", "1,000.01", "壹仟元零壹分"])
            self.assertEqual(
                row2_cells,
                ["0701280000007092000000", "33,037.31", "叁万叁仟零叁拾柒元叁角壹分"],
            )


class TestMergedPrintDocx(unittest.TestCase):
    """场景 v3-3：纯 XML 合并打印总档测试（merge_docx_files 与 export_merged_print_docx=True）。"""

    def test_merge_print_docx_readable_with_page_breaks_and_trailing_sectpr(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            tpl_path = _create_one_to_many_template(tmp_dir / "print_tpl.docx")
            xlsx_path = _create_synthetic_excel(tmp_dir / "list.xlsx")
            dataset = core.load_excel_data(str(xlsx_path))
            det = core.auto_detect_template(str(tpl_path), dataset, mode="auto")

            out_dir = tmp_dir / "out_print"
            summary = core.batch_generate(
                core.GenerationConfig(
                    template_path=str(tpl_path),
                    excel_path=str(xlsx_path),
                    output_dir=str(out_dir),
                    mappings=det.mappings,
                    filename_pattern="{索引号}_{行号}",
                    skip_hidden_rows=True,
                    export_merged_print_docx=True,
                )
            )
            self.assertEqual(summary.total, 3)
            self.assertEqual(summary.succeeded, 3)
            merged_path = Path(summary.merged_print_path)
            self.assertEqual(merged_path.name, "全部合并打印版.docx")
            self.assertTrue(merged_path.is_file())

            # 使用 python-docx 正常打开，验证所有 3 份文档的核心文本与表格全部存在
            doc = docx.Document(str(merged_path))
            # 每份模板有 2 张表，3 份共 6 张表
            self.assertEqual(len(doc.tables), 6)
            all_table_text = "\n".join(
                cell.text for tbl in doc.tables for row in tbl.rows for cell in row.cells
            )
            self.assertIn("03006044211", all_table_text)
            self.assertIn("0701280000007092000000", all_table_text)
            self.assertIn("000789", all_table_text)
            self.assertIn("丁公司", all_table_text)

            # 验证 XML 精确包含 N-1 = 2 个硬分页符，且 <w:sectPr> 唯一并位于 <w:body> 末尾
            with zipfile.ZipFile(merged_path, "r") as zin:
                root = ET.fromstring(zin.read("word/document.xml"))
            page_breaks = root.xpath(".//w:br[@w:type='page']", namespaces=NS)
            self.assertEqual(len(page_breaks), 2)

            body = root.find(f"{{{W_NS}}}body")
            self.assertIsNotNone(body)
            sect_prs = [c for c in body if c.tag == f"{{{W_NS}}}sectPr"]
            self.assertEqual(len(sect_prs), 1)
            self.assertEqual(list(body)[-1].tag, f"{{{W_NS}}}sectPr")

            # 直接调用 merge_docx_files 合并前 2 份文件 -> 1 个分页符
            direct_merged = tmp_dir / "direct_2.docx"
            core.merge_docx_files(
                [summary.items[0].output_path, summary.items[1].output_path],
                str(direct_merged),
            )
            self.assertTrue(direct_merged.is_file())
            with zipfile.ZipFile(direct_merged, "r") as zin:
                d_root = ET.fromstring(zin.read("word/document.xml"))
            self.assertEqual(len(d_root.xpath(".//w:br[@w:type='page']", namespaces=NS)), 1)


class TestControlLedgerExport(unittest.TestCase):
    """场景 v3-4：发函控制清单 Excel 导出测试（export_control_ledger 与 export_ledger=True）。"""

    def test_export_control_ledger_structure_and_merge_counts(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            tpl_path = _create_one_to_many_template(tmp_dir / "ledger_tpl.docx")
            xlsx_path = _create_synthetic_excel(tmp_dir / "list.xlsx")
            dataset = core.load_excel_data(str(xlsx_path))
            det = core.auto_detect_template(str(tpl_path), dataset, mode="auto")

            out_dir = tmp_dir / "out_ledger"
            cfg = core.GenerationConfig(
                template_path=str(tpl_path),
                excel_path=str(xlsx_path),
                output_dir=str(out_dir),
                mappings=det.mappings,
                filename_pattern="{单位名称-最新名称}",
                merge_group_columns=["单位名称-最新名称"],
                skip_hidden_rows=True,
                export_ledger=True,
            )
            summary = core.batch_generate(cfg)
            ledger_path = Path(summary.ledger_path)
            self.assertEqual(ledger_path.name, "发函控制清单.xlsx")
            self.assertTrue(ledger_path.is_file())

            wb = openpyxl.load_workbook(ledger_path)
            try:
                ws = wb["发函控制清单"]
                self.assertEqual(ws.freeze_panes, "A2")
                self.assertEqual(ws.auto_filter.ref, f"A1:{openpyxl.utils.get_column_letter(ws.max_column)}3")

                headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
                for required in (
                    "序号",
                    "生成状态",
                    "输出文件名",
                    "合并明细行数",
                    "Excel行号",
                    "单位名称-最新名称",
                    "账号",
                    "生成时间",
                    "发函/回函追踪备注",
                ):
                    self.assertIn(required, headers)

                merged_col = headers.index("合并明细行数") + 1
                rows_col = headers.index("Excel行号") + 1
                acct_col = headers.index("账号") + 1
                status_col = headers.index("生成状态") + 1

                # 第 1 条记录：甲公司（合并 2 行：Excel 行号 2, 3）
                self.assertEqual(ws.cell(2, status_col).value, "成功")
                self.assertEqual(ws.cell(2, merged_col).value, 2)
                self.assertEqual(ws.cell(2, rows_col).value, "2, 3")
                self.assertEqual(
                    ws.cell(2, acct_col).value,
                    "03006044211 / 0701280000007092000000",
                )

                # 第 2 条记录：丁公司（1 行：Excel 行号 6）
                self.assertEqual(ws.cell(3, merged_col).value, 1)
                self.assertEqual(ws.cell(3, rows_col).value, "6")
            finally:
                wb.close()

            # 直接调用 export_control_ledger，验证带 PDF 路径时自动包含“PDF文件”列
            summary.items[0].pdf_path = str(out_dir / "PDF导出" / "甲公司.pdf")
            custom_ledger = Path(
                core.export_control_ledger(
                    summary, dataset, cfg, ledger_path=str(tmp_dir / "with_pdf.xlsx")
                )
            )
            wb2 = openpyxl.load_workbook(custom_ledger)
            try:
                ws2 = wb2["发函控制清单"]
                hdrs2 = [ws2.cell(1, c).value for c in range(1, ws2.max_column + 1)]
                self.assertIn("PDF文件", hdrs2)
                pdf_col = hdrs2.index("PDF文件") + 1
                self.assertIn("甲公司.pdf", str(ws2.cell(2, pdf_col).value))
            finally:
                wb2.close()


class TestPdfExportMocked(unittest.TestCase):
    """场景 v3-5a：批量转 PDF（export_docx_to_pdf）COM 不可用与 COM 成功双路径 mock 测试。"""

    def test_export_docx_to_pdf_com_unavailable_graceful(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            f1 = tmp_dir / "a.docx"
            f2 = tmp_dir / "b.docx"
            f1.write_bytes(b"PK\x03\x04dummy1")
            f2.write_bytes(b"PK\x03\x04dummy2")

            fake_pythoncom = types.ModuleType("pythoncom")
            fake_pythoncom.CoInitialize = mock.Mock()
            fake_pythoncom.CoUninitialize = mock.Mock()

            fake_client = types.ModuleType("win32com.client")
            fake_client.DispatchEx = mock.Mock(side_effect=OSError("COM class not registered"))
            fake_win32com = types.ModuleType("win32com")
            fake_win32com.client = fake_client

            with mock.patch.object(sys, "platform", "win32"), mock.patch.dict(
                sys.modules,
                {
                    "pythoncom": fake_pythoncom,
                    "win32com": fake_win32com,
                    "win32com.client": fake_client,
                },
            ):
                res = core.export_docx_to_pdf(
                    [str(f1), str(f2)], pdf_output_dir=str(tmp_dir / "pdfs")
                )

            self.assertEqual(res.total, 2)
            self.assertEqual(res.succeeded, 0)
            self.assertEqual(res.failed, 2)
            self.assertTrue(any("未检测到可用的 Microsoft Word 或 WPS Office" in e for e in res.errors))
            fake_pythoncom.CoInitialize.assert_called_once()
            fake_pythoncom.CoUninitialize.assert_called_once()

            # 非 Windows 平台同样优雅降级不崩溃
            with mock.patch.object(sys, "platform", "linux"):
                res_linux = core.export_docx_to_pdf([str(f1)])
            self.assertEqual(res_linux.succeeded, 0)
            self.assertEqual(res_linux.failed, 1)
            self.assertTrue(any("仅 Windows 系统支持" in e for e in res_linux.errors))

    def test_export_docx_to_pdf_com_success_mocked(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            tmp_dir = Path(tmp)
            f1 = tmp_dir / "doc1.docx"
            f2 = tmp_dir / "doc2.docx"
            f1.write_bytes(b"PK\x03\x04dummy1")
            f2.write_bytes(b"PK\x03\x04dummy2")
            pdf_dir = tmp_dir / "PDF导出"

            opened_docs: List[mock.MagicMock] = []

            def fake_open(path_str: str, ReadOnly: bool = True) -> mock.MagicMock:
                doc_mock = mock.MagicMock()

                def fake_save_as2(dst_path: str, FileFormat: int = 17) -> None:
                    self.assertEqual(FileFormat, 17)
                    Path(dst_path).write_bytes(b"%PDF-1.4\n%MOCK\n")

                doc_mock.SaveAs2.side_effect = fake_save_as2
                opened_docs.append(doc_mock)
                return doc_mock

            word_app = mock.MagicMock()
            word_app.Documents.Open.side_effect = fake_open

            fake_pythoncom = types.ModuleType("pythoncom")
            fake_pythoncom.CoInitialize = mock.Mock()
            fake_pythoncom.CoUninitialize = mock.Mock()

            fake_client = types.ModuleType("win32com.client")
            fake_client.DispatchEx = mock.Mock(return_value=word_app)
            fake_win32com = types.ModuleType("win32com")
            fake_win32com.client = fake_client

            progress_events: List[Tuple[int, int, str]] = []

            with mock.patch.object(sys, "platform", "win32"), mock.patch.dict(
                sys.modules,
                {
                    "pythoncom": fake_pythoncom,
                    "win32com": fake_win32com,
                    "win32com.client": fake_client,
                },
            ):
                res = core.export_docx_to_pdf(
                    [str(f1), str(f2)],
                    pdf_output_dir=str(pdf_dir),
                    progress_callback=lambda cur, tot, p: progress_events.append((cur, tot, p)),
                )

            self.assertEqual(res.total, 2)
            self.assertEqual(res.succeeded, 2)
            self.assertEqual(res.failed, 0)
            self.assertEqual(res.engine_name, "Microsoft Word")
            self.assertEqual(res.errors, [])
            self.assertEqual(len(res.pdf_paths), 2)
            self.assertTrue((pdf_dir / "doc1.pdf").is_file())
            self.assertTrue((pdf_dir / "doc2.pdf").is_file())
            self.assertEqual(len(progress_events), 2)
            for dm in opened_docs:
                dm.Close.assert_called_once_with(False)
            word_app.Quit.assert_called_once()
            fake_pythoncom.CoUninitialize.assert_called_once()


if __name__ == "__main__":
    unittest.main()
