# -*- coding: utf-8 -*-
"""银行对账单 PDF 自动识别工具 - 自动化测试套件。

覆盖范围：
1. 纯逻辑单元测试（公司简称、银行识别、多字段行拆分、金额校验与期末余额选取、索引号分配、损坏/空白 PDF 容错）。
2. 多种银行版式的合成对账单 PDF 解析测试（招行/建行/农行/中行/加密文件等）。
3. Excel 导出格式校验与《银行询证函批量生成工具》端到端互通测试。
"""

from __future__ import annotations

import importlib.util
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

import openpyxl

try:
    import pymupdf as fitz  # type: ignore
except Exception:  # pragma: no cover
    import fitz  # type: ignore


PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

import statement_core as sc  # noqa: E402


CONFIRM_TOOL_CORE = (
    PROJECT_ROOT.parent / "bank-confirmation-tool" / "core.py"
)


def _load_confirm_tool_core():
    spec = importlib.util.spec_from_file_location(
        "bank_confirmation_tool_core", str(CONFIRM_TOOL_CORE)
    )
    if spec is None or spec.loader is None:
        raise RuntimeError(f"无法加载模块：{CONFIRM_TOOL_CORE}")
    module = importlib.util.module_from_spec(spec)
    sys.modules[spec.name] = module
    spec.loader.exec_module(module)
    return module


class TestStatementCoreUnits(unittest.TestCase):
    """纯逻辑单元测试（不依赖外部 PDF 或真值表）。"""

    def test_extract_company_short(self):
        cases = [
            ("浙江星河企业管理有限公司", "", "星河"),
            ("杭州远航数字科技有限公司", "", "远航"),
            ("丽水青山企业管理合伙企业（有限合伙）", "", "青山"),
            ("温州明月企业管理合伙企业(有限合伙)", "", "明月"),
            ("深圳市云帆信息科技有限公司", "", "云帆"),
            ("上海市青禾企业管理咨询合伙企业（有限合伙）", "", "青禾"),
            ("中国示例投资管理有限公司", "", "示例"),
            ("江苏江海商贸有限公司", "", "江海"),
            ("北京城有限公司", "", "北京城"),  # 去掉前缀后仅剩 1 字，保留原样
            ("", "目录兜底", "目录兜底"),
            ("   ", "备选简称", "备选简称"),
        ]
        for company, fallback, expected in cases:
            with self.subTest(company=company, fallback=fallback):
                self.assertEqual(sc.extract_company_short(company, fallback), expected)

    def test_identify_bank_header_spaces_and_no_body_pollution(self):
        # 1. 页眉带空格（如北京银行）
        short, legal = sc.identify_bank("", "北 京 银 行 客户电子对账单", "statement.pdf")
        self.assertEqual((short, legal), ("北京", "北京银行股份有限公司"))

        # 2. 开户行优先
        short, legal = sc.identify_bank(
            "江苏银行股份有限公司杭州拱墅支行", "客户对账单", "other.pdf"
        )
        self.assertEqual((short, legal), ("江苏", "江苏银行股份有限公司"))

        # 3. 文件名别名兜底（如湖州银行、农商联合）
        short, legal = sc.identify_bank("", "企业客户对账单", "示例湖州12月对账单.pdf")
        self.assertEqual((short, legal), ("湖州", "湖州银行股份有限公司"))

        short, legal = sc.identify_bank("", "对账单明细", "示例联合12月.pdf")
        self.assertEqual(
            (short, legal), ("农商", "浙江丽水莲都农村商业银行股份有限公司")
        )

        # 4. 页眉截取逻辑隔离正文对手行，不被交易明细中的他行名称污染
        page = sc.PageData(
            index=0,
            lines=[
                sc.Cell(0, 20, 20, 200, 34, "平 安 银 行 电子对账单"),
                sc.Cell(0, 20, 45, 220, 58, "账号：15900000000001"),
                sc.Cell(0, 20, 90, 80, 102, "交易日期"),
                sc.Cell(0, 100, 90, 200, 102, "对方户名"),
                sc.Cell(0, 250, 90, 310, 102, "余额"),
                sc.Cell(0, 20, 115, 80, 128, "2025-12-31"),
                sc.Cell(0, 100, 115, 240, 128, "中国工商银行股份有限公司"),
                sc.Cell(0, 250, 115, 310, 128, "100.00"),
            ],
            words=[],
        )
        hdr_lines = sc._extract_header_lines(page)
        hdr_text = "\n".join(c.text for c in hdr_lines)
        self.assertNotIn("工商银行", hdr_text)
        self.assertEqual(
            sc.identify_bank("", hdr_text, "test.pdf"),
            ("平安", "平安银行股份有限公司"),
        )

        # 5. 页眉无银行、正文出现对手行时，通过文件名兜底而非正文对手行
        page_no_hdr_bank = sc.PageData(
            index=0,
            lines=[
                sc.Cell(0, 20, 20, 200, 34, "企业活期账户明细表"),
                sc.Cell(0, 20, 45, 220, 58, "账号：811288392000983"),
                sc.Cell(0, 20, 90, 80, 102, "记账日期"),
                sc.Cell(0, 100, 115, 240, 128, "招商银行股份有限公司杭州分行"),
            ],
            words=[],
        )
        hdr_text2 = "\n".join(c.text for c in sc._extract_header_lines(page_no_hdr_bank))
        self.assertNotIn("招商银行", hdr_text2)
        self.assertEqual(
            sc.identify_bank("", hdr_text2, "示例湖州12月对账单.pdf"),
            ("湖州", "湖州银行股份有限公司"),
        )

    def test_split_multi_field_line(self):
        # 不误拆单字段内的字间空格
        c1 = sc.Cell(0, 10.0, 20.0, 210.0, 32.0, "账  号:15900000000001")
        res1 = sc._split_multi_field_line(c1)
        self.assertEqual(len(res1), 1)
        self.assertEqual(res1[0].text, "账  号:15900000000001")

        c2 = sc.Cell(
            0, 10.0, 40.0, 320.0, 52.0, "户    名：温州示例乙企业管理合伙企业（有限合伙）"
        )
        res2 = sc._split_multi_field_line(c2)
        self.assertEqual(len(res2), 1)
        self.assertEqual(res2[0].text, c2.text)

        # 正确拆开北京银行一行三字段
        c3 = sc.Cell(
            0,
            20.0,
            60.0,
            520.0,
            72.0,
            "户名：示例丙企业管理合伙企业（有限合伙）  账号：20000000000000000000001  币种：人民币",
        )
        res3 = sc._split_multi_field_line(c3)
        self.assertEqual(len(res3), 3)
        self.assertEqual(res3[0].text, "户名：示例丙企业管理合伙企业（有限合伙）")
        self.assertEqual(res3[1].text, "账号：20000000000000000000001")
        self.assertEqual(res3[2].text, "币种：人民币")
        self.assertLess(res3[0].x0, res3[1].x0)
        self.assertLess(res3[1].x0, res3[2].x0)
        self.assertAlmostEqual(res3[0].x0, 20.0, places=3)
        self.assertAlmostEqual(res3[-1].x1, 520.0, places=3)

    def test_validate_money_labeled_and_pick_closing_from_rows(self):
        # _validate_money_labeled 支持 1 位小数、整数、千分位、带「元」与前导冒号
        self.assertAlmostEqual(sc._validate_money_labeled("324020.8"), 324020.8, places=2)
        self.assertAlmostEqual(
            sc._validate_money_labeled("1,234,567.89元"), 1234567.89, places=2
        )
        self.assertAlmostEqual(
            sc._validate_money_labeled("： 98,765.4 元"), 98765.4, places=2
        )
        self.assertAlmostEqual(sc._validate_money_labeled("1000"), 1000.0, places=2)
        self.assertAlmostEqual(sc._validate_money_labeled("-12.5"), -12.5, places=2)
        self.assertIsNone(sc._validate_money_labeled("人民币"))
        self.assertIsNone(sc._validate_money_labeled("12.345"))
        # 对比严格两位小数校验
        self.assertIsNone(sc._validate_money("324020.8"))
        self.assertAlmostEqual(sc._validate_money("324,020.80"), 324020.8, places=2)

        # pick_closing_from_rows 正序（取最大日期的最后一行）
        asc_rows = [
            sc.TxnRow(0, 100.0, "2025-12-01", 1000.00),
            sc.TxnRow(0, 120.0, "2025-12-15", 2500.50),
            sc.TxnRow(0, 140.0, "2025-12-31", 3100.00),
            sc.TxnRow(0, 160.0, "2025-12-31", 3240.80),
        ]
        bal, dt, direction = sc.pick_closing_from_rows(asc_rows)
        self.assertAlmostEqual(bal, 3240.80, places=2)
        self.assertEqual(dt, "2025-12-31")
        self.assertEqual(direction, "正序")

        # pick_closing_from_rows 倒序（取最大日期的第一行）
        desc_rows = [
            sc.TxnRow(0, 100.0, "2025-12-31", 3240.80),
            sc.TxnRow(0, 120.0, "2025-12-31", 3100.00),
            sc.TxnRow(0, 140.0, "2025-12-15", 2500.50),
            sc.TxnRow(0, 160.0, "2025-12-01", 1000.00),
        ]
        bal, dt, direction = sc.pick_closing_from_rows(desc_rows)
        self.assertAlmostEqual(bal, 3240.80, places=2)
        self.assertEqual(dt, "2025-12-31")
        self.assertEqual(direction, "倒序")

        # 空明细
        self.assertEqual(sc.pick_closing_from_rows([]), (None, "", ""))

    def test_assign_index_numbers(self):
        recs = [
            sc.StatementRecord(
                source_file="a.pdf",
                company="浙江星河企业管理有限公司",
                company_short="星河",
                bank_short="浙商",
            ),
            sc.StatementRecord(
                source_file="b.pdf",
                company="浙江星河企业管理有限公司",
                company_short="星河",
                bank_short="平安",
                index_no="手工自定义-99",
            ),
            sc.StatementRecord(
                source_file="c.pdf",
                company="浙江星河企业管理有限公司",
                company_short="星河",
                bank_short="江苏",
            ),
            sc.StatementRecord(
                source_file="d.pdf",
                company="温州示例甲企业管理有限公司",
                company_short="示例甲",
                bank_short="上海",
            ),
        ]
        sc.assign_index_numbers(recs)
        self.assertEqual(recs[0].index_no, "星河-浙商-1")
        self.assertEqual(recs[1].index_no, "手工自定义-99")
        self.assertEqual(recs[2].index_no, "星河-江苏-2")
        self.assertEqual(recs[3].index_no, "示例甲-上海-1")

    def test_generated_indices_reserve_existing_and_other_company_short_names(self):
        records = [
            sc.StatementRecord(source_file="a.pdf", company="A", company_short="甲", bank_short="示例行"),
            sc.StatementRecord(source_file="b.pdf", company="B", company_short="甲", bank_short="示例行"),
            sc.StatementRecord(source_file="c.pdf", company="A", company_short="甲", bank_short="示例行", index_no="甲-示例行-1"),
        ]
        sc.assign_index_numbers(records)
        self.assertEqual([r.index_no for r in records], ["甲-示例行-2", "甲-示例行-3", "甲-示例行-1"])
        sc.assign_index_numbers(records)
        self.assertEqual([r.index_no for r in records], ["甲-示例行-2", "甲-示例行-3", "甲-示例行-1"])

    def test_scan_continues_after_ocr_engine_error(self):
        from unittest import mock

        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            for name in ("a.pdf", "b.pdf"):
                with fitz.open() as doc:
                    doc.new_page()
                    doc.save(root / name)
            attempts = [RuntimeError("synthetic OCR init failed"), ([], "synthetic no text")]
            with mock.patch.object(sc, "_try_ocr_pdf_pages", side_effect=attempts) as ocr:
                summary = sc.scan_statements([str(root)], enable_ocr=True)
            self.assertEqual(ocr.call_count, 2)
            self.assertEqual((summary.total_files, summary.total_records, summary.failed), (2, 2, 2))
            self.assertIn("synthetic OCR init failed", summary.records[0].note_text)
            self.assertIn("synthetic no text", summary.records[1].note_text)

    def test_corrupted_and_blank_pdf_graceful_failure(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            tmp = Path(tmpdir)

            # 1. 损坏 PDF
            bad_pdf = tmp / "corrupted.pdf"
            bad_pdf.write_bytes(b"NOT A VALID PDF FILE CONTENT 1234567890")
            bad_recs = sc.parse_statement_pdf(str(bad_pdf), enable_ocr=False)
            self.assertEqual(len(bad_recs), 1)
            self.assertEqual(bad_recs[0].status, "失败")
            self.assertIn("PDF 读取失败", bad_recs[0].note_text)

            # 2. 纯空白 1 页无文字层 PDF
            blank_pdf = tmp / "blank_scan.pdf"
            doc = fitz.open()
            doc.new_page(width=595, height=842)
            doc.save(str(blank_pdf))
            doc.close()

            blank_recs = sc.parse_statement_pdf(str(blank_pdf), enable_ocr=False)
            self.assertEqual(len(blank_recs), 1)
            self.assertEqual(blank_recs[0].status, "失败")
            self.assertIn("无文字层", blank_recs[0].note_text)
            self.assertIn("OCR", blank_recs[0].note_text)


class TestExcelExportAndCrossToolInterop(unittest.TestCase):
    """Excel 导出样式校验 + 与《银行询证函批量生成工具》端到端互通测试。"""

    def test_exported_text_is_not_an_excel_formula(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            out = Path(tmpdir) / "synthetic.xlsx"
            record = sc.StatementRecord(source_file="=1+1.pdf", company="=1+1", closing_balance=42.50)
            sc.export_statements_to_excel([record], str(out))
            wb = openpyxl.load_workbook(out, data_only=False)
            try:
                ws = wb["发函整理"]
                self.assertEqual(ws["A2"].value, "=1+1")
                self.assertEqual(ws["A2"].data_type, "s")
                self.assertEqual(ws["B2"].value, 42.5)
                self.assertEqual(ws["B2"].data_type, "n")
                self.assertEqual(ws["M2"].data_type, "s")
            finally:
                wb.close()

    def test_excel_export_structure_and_formatting(self):
        records = [
            sc.StatementRecord(
                source_file="上海银行12月.pdf",
                company="温州示例甲企业管理有限公司",
                account_no="03000000001",
                branch="上海银行杭州拱墅支行",
                bank_name="上海银行股份有限公司",
                bank_short="上海",
                currency="人民币",
                period="2025-12-01 至 2025-12-31",
                last_txn_date="2025-12-31",
                closing_balance=47526.01,
                balance_source="期末余额标签+明细末行一致",
                confirm_header="上海银行股份有限公司杭州拱墅支行",
                index_no="示例甲-上海-1",
                status="成功",
            ),
            sc.StatementRecord(
                source_file="南京银行12月.pdf",
                company="温州示例乙企业管理合伙企业（有限合伙）",
                account_no="0701000000000000000001",
                branch="南京银行杭州分行营业部",
                bank_name="南京银行股份有限公司",
                bank_short="南京",
                currency="人民币",
                period="2025-12-01 至 2025-12-31",
                last_txn_date="2025-12-29",
                closing_balance=499826.62,
                balance_source="期末余额标签",
                confirm_header="南京银行股份有限公司杭州分行",
                index_no="示例乙-南京-1",
                status="需核对",
                notes=["明细末行余额与期末余额标签不一致，请核对"],
            ),
            sc.StatementRecord(
                source_file="扫描件失败.pdf",
                company="",
                account_no="",
                closing_balance=None,
                status="失败",
                notes=["PDF 无文字层（可能为扫描件）"],
            ),
        ]

        with tempfile.TemporaryDirectory() as tmpdir:
            out_xlsx = Path(tmpdir) / "银行发函清单.xlsx"
            saved = sc.export_statements_to_excel(records, str(out_xlsx))
            self.assertEqual(Path(saved), out_xlsx)
            self.assertTrue(out_xlsx.is_file())

            wb = openpyxl.load_workbook(out_xlsx)
            try:
                self.assertEqual(wb.sheetnames, ["发函整理", "扫描汇总"])

                ws = wb["发函整理"]
                expected_headers = [
                    "单位名称",
                    "银行余额",
                    "银行账号",
                    "函证抬头",
                    "索引号",
                    "币种",
                    "开户行（对账单原值）",
                    "对账期间",
                    "末笔交易日期",
                    "余额来源",
                    "识别状态",
                    "核对提示",
                    "来源文件",
                ]
                actual_headers = [ws.cell(1, c).value for c in range(1, len(expected_headers) + 1)]
                self.assertEqual(actual_headers, expected_headers)

                # 第 2 行（成功）：账号前导零 + 文本格式 @ + 数值格式 #,##0.00 + 无异常底色
                self.assertEqual(ws.cell(2, 3).value, "03000000001")
                self.assertIsInstance(ws.cell(2, 3).value, str)
                self.assertEqual(ws.cell(2, 3).number_format, "@")
                self.assertAlmostEqual(ws.cell(2, 2).value, 47526.01, places=2)
                self.assertEqual(ws.cell(2, 2).number_format, "#,##0.00")
                self.assertIsNone(ws.cell(2, 1).fill.fill_type)

                # 第 3 行（需核对）：账号前导零保留 + 浅黄底色 FFFBEB
                self.assertEqual(ws.cell(3, 3).value, "0701000000000000000001")
                self.assertEqual(ws.cell(3, 3).number_format, "@")
                self.assertEqual(ws.cell(3, 1).fill.fill_type, "solid")
                self.assertTrue(str(ws.cell(3, 1).fill.start_color.rgb).endswith("FFFBEB"))

                # 第 4 行（失败）：浅红底色 FEF2F2
                self.assertEqual(ws.cell(4, 1).fill.fill_type, "solid")
                self.assertTrue(str(ws.cell(4, 1).fill.start_color.rgb).endswith("FEF2F2"))

                # Sheet 2：扫描汇总
                ws2 = wb["扫描汇总"]
                stats = {
                    ws2.cell(r, 1).value: ws2.cell(r, 2).value
                    for r in range(2, ws2.max_row + 1)
                }
                self.assertEqual(stats["识别账户总数"], 3)
                self.assertEqual(stats["自动识别成功"], 1)
                self.assertEqual(stats["需人工核对"], 1)
                self.assertEqual(stats["识别失败"], 1)
                self.assertAlmostEqual(stats["已识别余额合计"], 47526.01 + 499826.62, places=2)
                self.assertEqual(ws2.cell(6, 2).number_format, "#,##0.00")
            finally:
                wb.close()

    @unittest.skipUnless(
        CONFIRM_TOOL_CORE.is_file(),
        "未找到同级目录下的 bank-confirmation-tool/core.py，跳过跨工具互通测试",
    )
    def test_exported_excel_interoperates_with_confirmation_tool(self):
        confirm_core = _load_confirm_tool_core()

        records = [
            sc.StatementRecord(
                source_file="上海银行12月.pdf",
                company="温州示例甲企业管理有限公司",
                account_no="03000000001",
                branch="上海银行杭州拱墅支行",
                bank_name="上海银行股份有限公司",
                bank_short="上海",
                currency="人民币",
                period="2025-12-01 至 2025-12-31",
                last_txn_date="2025-12-31",
                closing_balance=47526.01,
                balance_source="期末余额标签+明细末行一致",
                confirm_header="上海银行股份有限公司杭州拱墅支行",
                index_no="示例甲-上海-1",
                status="成功",
            ),
            sc.StatementRecord(
                source_file="南京银行12月.pdf",
                company="温州示例乙企业管理合伙企业（有限合伙）",
                account_no="0701000000000000000001",
                branch="南京银行杭州分行营业部",
                bank_name="南京银行股份有限公司",
                bank_short="南京",
                currency="人民币",
                period="2025-12-01 至 2025-12-31",
                last_txn_date="2025-12-31",
                closing_balance=499826.62,
                balance_source="期末余额标签+明细末行一致",
                confirm_header="南京银行股份有限公司杭州分行",
                index_no="示例乙-南京-1",
                status="成功",
            ),
        ]

        with tempfile.TemporaryDirectory() as tmpdir:
            tmp = Path(tmpdir)
            xlsx_path = tmp / "发函清单_导出.xlsx"
            out_dir = tmp / "out_docx"

            sc.export_statements_to_excel(records, str(xlsx_path))

            dataset = confirm_core.load_excel_data(str(xlsx_path))
            self.assertEqual(dataset.active_sheet, "发函整理")
            col_map = confirm_core.auto_match_bank_columns(dataset.headers)
            self.assertEqual(col_map.missing_required(), [])
            self.assertEqual(col_map.company, "单位名称")
            self.assertEqual(col_map.balance, "银行余额")
            self.assertEqual(col_map.account_no, "银行账号")
            self.assertEqual(col_map.bank_header, "函证抬头")
            self.assertEqual(col_map.index_no, "索引号")
            self.assertEqual(col_map.currency, "币种")

            cfg = confirm_core.BankGenerationConfig(
                excel_path=str(xlsx_path),
                output_dir=str(out_dir),
                column_mapping=col_map,
            )
            gen_summary = confirm_core.batch_generate_bank_confirmations(cfg)
            self.assertEqual(gen_summary.total, 2)
            self.assertEqual(gen_summary.succeeded, 2)
            self.assertEqual(gen_summary.failed, 0)

            for rec, item in zip(records, gen_summary.items):
                self.assertEqual(item.status, "ok")
                docx_file = Path(item.output_path)
                self.assertTrue(docx_file.is_file(), f"未生成 docx：{docx_file}")
                with zipfile.ZipFile(docx_file, "r") as zf:
                    xml_text = zf.read("word/document.xml").decode("utf-8")
                self.assertIn(rec.company, xml_text)
                self.assertIn(rec.account_no, xml_text)
                self.assertIn(rec.confirm_header, xml_text)
                self.assertIn(rec.index_no, xml_text)
                self.assertIn(f"{rec.closing_balance:,.2f}", xml_text)


class TestExtendedBankFormats(unittest.TestCase):
    """覆盖招行/建行/农行/中行/浦发/兴业/中信/宁波/外资行/未收录地方农商行及加密 PDF 适配测试。"""

    @staticmethod
    def _make_pdf(path: Path, lines_xy: list[tuple[float, float, str]], encrypt_user: str = "") -> None:
        doc = fitz.open()
        pg = doc.new_page(width=595, height=842)
        for x, y, txt in lines_xy:
            pg.insert_text((x, y), txt, fontsize=10, fontname="china-s")
        if encrypt_user:
            doc.save(
                str(path),
                encryption=fitz.PDF_ENCRYPT_AES_256,
                user_pw=encrypt_user,
                owner_pw="owner123",
            )
        else:
            doc.save(str(path))
        doc.close()

    def test_cmb_statement_with_currency_prefix_and_online_balance(self):
        """招商银行：人民币账号、账户全称、¥ 符号金额、联机余额列。"""
        with tempfile.TemporaryDirectory() as tmpdir:
            pdf = Path(tmpdir) / "招行对账单.pdf"
            self._make_pdf(
                pdf,
                [
                    (180, 40, "招商银行企业对账单"),
                    (40, 70, "账户全称：甲科技有限公司"),
                    (40, 88, "人民币账号：7559 0000 0000 601"),
                    (320, 88, "开户网点：招商银行深圳高新园支行"),
                    (40, 106, "对账期间：2025-12-01 至 2025-12-31"),
                    (320, 106, "币种：人民币"),
                    (40, 132, "交易日期"),
                    (140, 132, "借方金额"),
                    (230, 132, "贷方金额"),
                    (330, 132, "联机余额"),
                    (40, 152, "2025-12-05"),
                    (140, 152, "0.00"),
                    (230, 152, "¥50,000.00"),
                    (330, 152, "¥150,000.00"),
                    (40, 172, "2025-12-28"),
                    (140, 172, "¥12,345.67"),
                    (230, 172, "0.00"),
                    (330, 172, "¥137,654.33"),
                ],
            )
            recs = sc.parse_statement_pdf(str(pdf))
            self.assertEqual(len(recs), 1)
            r = recs[0]
            self.assertEqual(r.status, "成功")
            self.assertEqual(r.company, "甲科技有限公司")
            self.assertEqual(r.account_no, "755900000000601")
            self.assertEqual(r.bank_short, "招商")
            self.assertEqual(r.confirm_header, "招商银行股份有限公司深圳高新园支行")
            self.assertAlmostEqual(r.closing_balance, 137654.33, places=2)
            self.assertEqual(r.last_txn_date, "2025-12-28")

    def test_ccb_multi_account_balance_summary_table(self):
        """建设银行：单页多账户《银企余额对账单》汇总表（无流水日期列）。"""
        with tempfile.TemporaryDirectory() as tmpdir:
            pdf = Path(tmpdir) / "建行余额对账单.pdf"
            self._make_pdf(
                pdf,
                [
                    (170, 40, "中国建设银行银企余额对账单"),
                    (40, 70, "客户名称：乙实业有限公司"),
                    (320, 70, "开户行：中国建设银行杭州文晖支行"),
                    (40, 88, "对账日期：2025-12-31"),
                    (40, 120, "账号"),
                    (220, 120, "币种"),
                    (330, 120, "期末余额"),
                    (40, 145, "33000000000000000001"),
                    (220, 145, "人民币"),
                    (330, 145, "¥280,000.50"),
                    (40, 168, "03000000000000000001"),
                    (220, 168, "美元"),
                    (330, 168, "12,500.00"),
                ],
            )
            recs = sc.parse_statement_pdf(str(pdf))
            self.assertEqual(len(recs), 2)
            self.assertEqual(recs[0].account_no, "33000000000000000001")
            self.assertAlmostEqual(recs[0].closing_balance, 280000.50, places=2)
            self.assertEqual(recs[0].bank_short, "建行")
            self.assertEqual(recs[0].confirm_header, "中国建设银行股份有限公司杭州文晖支行")
            self.assertEqual(recs[0].balance_source, "余额对账单汇总表")
            self.assertEqual(recs[1].account_no, "03000000000000000001")
            self.assertEqual(recs[1].currency, "美元")
            self.assertAlmostEqual(recs[1].closing_balance, 12500.00, places=2)

    def test_abc_zero_transaction_fallback_to_opening_balance(self):
        """农业银行：本期无交易记录时沿用期初余额并提示核对。"""
        with tempfile.TemporaryDirectory() as tmpdir:
            pdf = Path(tmpdir) / "农行无交易对账单.pdf"
            self._make_pdf(
                pdf,
                [
                    (170, 40, "中国农业银行对公对账单"),
                    (40, 70, "户名：丙商贸有限公司"),
                    (40, 88, "核心账号：19000000000000001"),
                    (320, 88, "开户银行：中国农业银行宁波鄞州支行"),
                    (40, 106, "期初余额：88,500.00元"),
                    (40, 130, "本期无发生额，共 0 笔交易记录。"),
                ],
            )
            recs = sc.parse_statement_pdf(str(pdf))
            self.assertEqual(len(recs), 1)
            r = recs[0]
            self.assertEqual(r.bank_short, "农行")
            self.assertEqual(r.account_no, "19000000000000001")
            self.assertAlmostEqual(r.closing_balance, 88500.00, places=2)
            self.assertEqual(r.balance_source, "无交易沿用期初余额")
            self.assertEqual(r.status, "需核对")

    def test_boc_slash_dates_and_book_balance(self):
        """中国银行：结算账号、账面余额、斜杠日期 2025/12/31。"""
        with tempfile.TemporaryDirectory() as tmpdir:
            pdf = Path(tmpdir) / "中行对账单.pdf"
            self._make_pdf(
                pdf,
                [
                    (170, 40, "中国银行企业对账单"),
                    (40, 70, "单位全称：丁机电有限公司"),
                    (40, 88, "结算账号：452000000000"),
                    (320, 88, "开户行：中国银行上海陆家嘴支行"),
                    (40, 106, "账面余额：CNY 64,200.80"),
                    (40, 132, "起息日"),
                    (140, 132, "支出"),
                    (230, 132, "收入"),
                    (330, 132, "结余"),
                    (40, 152, "2025/12/31"),
                    (140, 152, "0.00"),
                    (230, 152, "200.80"),
                    (330, 152, "64,200.80"),
                ],
            )
            recs = sc.parse_statement_pdf(str(pdf))
            self.assertEqual(len(recs), 1)
            r = recs[0]
            self.assertEqual(r.status, "成功")
            self.assertEqual(r.bank_short, "中行")
            self.assertEqual(r.confirm_header, "中国银行股份有限公司上海陆家嘴支行")
            self.assertEqual(r.account_no, "452000000000")
            self.assertAlmostEqual(r.closing_balance, 64200.80, places=2)

    def test_extended_bank_dictionary_foreign_and_unlisted_local_bank(self):
        """校验股份制/城商/外资行及未收录县级农商行自动识别。"""
        cases = [
            ("宁波银行杭州城西支行", "", "", "宁波", "宁波银行股份有限公司"),
            ("上海浦东发展银行杭州分行", "", "", "浦发", "上海浦东发展银行股份有限公司"),
            ("兴业银行温州鹿城支行", "", "", "兴业", "兴业银行股份有限公司"),
            ("中信银行苏州工业园区支行", "", "", "中信", "中信银行股份有限公司"),
            ("中国民生银行南京分行", "", "", "民生", "中国民生银行股份有限公司"),
            ("中国邮政储蓄银行杭州市分行", "", "", "邮储", "中国邮政储蓄银行股份有限公司"),
            ("杭州联合农村商业银行古荡支行", "", "", "杭联", "杭州联合农村商业银行股份有限公司"),
            ("汇丰银行（中国）有限公司上海分行", "", "", "汇丰", "汇丰银行（中国）有限公司"),
            # 未收录的地方县级农商行，应自动提取法人全称
            ("浙江安吉农村商业银行股份有限公司递铺支行", "", "", "安吉农商", "浙江安吉农村商业银行股份有限公司"),
        ]
        for branch, hdr, fname, exp_short, exp_legal in cases:
            with self.subTest(branch=branch):
                short, legal = sc.identify_bank(branch, hdr, fname)
                self.assertEqual(short, exp_short)
                self.assertEqual(legal, exp_legal)

    def test_encrypted_pdf_graceful_message(self):
        """加密 PDF 应给出清晰中文提示而不崩溃。"""
        with tempfile.TemporaryDirectory() as tmpdir:
            pdf = Path(tmpdir) / "encrypted.pdf"
            self._make_pdf(pdf, [(40, 40, "加密测试")], encrypt_user="secret123")
            recs = sc.parse_statement_pdf(str(pdf))
            self.assertEqual(len(recs), 1)
            self.assertEqual(recs[0].status, "失败")
            self.assertIn("加密", recs[0].note_text)


if __name__ == "__main__":
    unittest.main()
