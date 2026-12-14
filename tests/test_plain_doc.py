import base64
from contextlib import redirect_stdout
import io
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
from urllib.parse import quote
import zipfile
import zlib

REPO_ROOT = Path(__file__).resolve().parents[1]
PLAIN_DOC_SCRIPTS = REPO_ROOT / "skills" / "plain-doc" / "scripts"
sys.path.insert(0, str(PLAIN_DOC_SCRIPTS))

import lint_doc  # noqa: E402


def _make_minimal_docx(path: Path, paragraphs: list[str], tables: list[list[list[str]]] | None = None) -> None:
    """Create a valid minimal .docx using stdlib zipfile only."""
    w_ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    body_parts: list[str] = []
    for p in paragraphs:
        esc = p.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        body_parts.append(f"<w:p><w:r><w:t>{esc}</w:t></w:r></w:p>")
    for tbl in tables or []:
        rows_xml = []
        for row in tbl:
            cells_xml = []
            for cell in row:
                esc = cell.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                cells_xml.append(f"<w:tc><w:p><w:r><w:t>{esc}</w:t></w:r></w:p></w:tc>")
            rows_xml.append("<w:tr>" + "".join(cells_xml) + "</w:tr>")
        body_parts.append("<w:tbl>" + "".join(rows_xml) + "</w:tbl>")
    doc_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:document xmlns:w="{w_ns}"><w:body>{"".join(body_parts)}</w:body></w:document>'
    )
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("word/document.xml", doc_xml.encode("utf-8"))


def _make_minimal_xlsx(path: Path, sheet_name: str, rows: list[list[str]]) -> None:
    """Create a valid minimal .xlsx with sharedStrings using stdlib zipfile only."""
    shared: list[str] = []
    shared_idx: dict[str, int] = {}

    def _intern(s: str) -> int:
        if s not in shared_idx:
            shared_idx[s] = len(shared)
            shared.append(s)
        return shared_idx[s]

    row_xmls: list[str] = []
    for r_idx, row in enumerate(rows, start=1):
        c_xmls = []
        for c_idx, val in enumerate(row):
            col_letter = chr(ord("A") + c_idx)
            s_i = _intern(val)
            c_xmls.append(f'<c r="{col_letter}{r_idx}" t="s"><v>{s_i}</v></c>')
        row_xmls.append(f'<row r="{r_idx}">{"".join(c_xmls)}</row>')

    ss_items = "".join(
        f"<si><t>{s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')}</t></si>" for s in shared
    )
    ss_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{ss_items}</sst>'
    )
    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>{"".join(row_xmls)}</sheetData></worksheet>'
    )
    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets><sheet name="{sheet_name}" sheetId="1" r:id="rId1"/></sheets></workbook>'
    )
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        "</Relationships>"
    )
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("xl/sharedStrings.xml", ss_xml.encode("utf-8"))
        zf.writestr("xl/workbook.xml", wb_xml.encode("utf-8"))
        zf.writestr("xl/_rels/workbook.xml.rels", rels_xml.encode("utf-8"))
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml.encode("utf-8"))


class YamlAndOverlayTest(unittest.TestCase):
    def test_零依赖YAML解析器处理列表映射正则与注释并与PyYAML一致(self):
        sample = (
            "\ufeff# 顶部注释\r\n"
            "whitelist_business:\r\n"
            "  - PDF # 行尾注释\r\n"
            "  - 'Word'\r\n"
            "  - \"Excel\"\r\n"
            "protected_terms: [提交人, 请稍后重试]\r\n"
            "forbidden_business:\r\n"
            "  悲观锁: 并发修改锁定保护\r\n"
            "  re:SHA-?256: 文件校验值\r\n"
            "  \"re:(?<![A-Za-z0-9_])REQ-[0-9]+(?![A-Za-z0-9_])\": \"删除内部需求编号\"\r\n"
            "forbid_casual_variants: {}\r\n"
            "forbid_corner_quotes: false\r\n"
        )
        parsed = lint_doc.parse_simple_yaml(sample)
        self.assertEqual(parsed["whitelist_business"], ["PDF", "Word", "Excel"])
        self.assertEqual(parsed["protected_terms"], ["提交人", "请稍后重试"])
        self.assertEqual(parsed["forbidden_business"]["re:SHA-?256"], "文件校验值")
        self.assertEqual(
            parsed["forbidden_business"]["re:(?<![A-Za-z0-9_])REQ-[0-9]+(?![A-Za-z0-9_])"],
            "删除内部需求编号",
        )
        self.assertEqual(parsed["forbid_casual_variants"], {})
        self.assertIs(parsed["forbid_corner_quotes"], False)

        # Verify 100% parity with PyYAML on base_rules.yaml and sample when installed
        if lint_doc._pyyaml is not None:
            self.assertEqual(parsed, lint_doc._pyyaml.safe_load(sample))
            base_text = lint_doc.BASE_RULES_PATH.read_text(encoding="utf-8")
            self.assertEqual(
                lint_doc.parse_simple_yaml(base_text),
                lint_doc._pyyaml.safe_load(base_text),
            )

    def test_四层词表覆盖深合并且支持父目录与环境变量发现(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            user_cfg = root / "user-glossary.yaml"
            user_cfg.write_text(
                "whitelist_business:\n  - CUSTOM_U\nforbidden_common:\n  用户黑话: 用户替换\n",
                encoding="utf-8",
            )
            # 1) Parent-directory walk-up discovery (.plain-doc/glossary.yaml)
            project_repo = root / "app-project"
            (project_repo / ".plain-doc").mkdir(parents=True)
            (project_repo / ".plain-doc" / "glossary.yaml").write_text(
                "whitelist_business:\n  - CORP\nforbidden_common:\n  内部视图词: 订单明细\n  赋能: 改为具体能力\n",
                encoding="utf-8",
            )
            nested_target = project_repo / "docs" / "guides" / "manual.md"
            nested_target.parent.mkdir(parents=True)
            nested_target.write_text("# 使用手册\n", encoding="utf-8")

            # 2) Companion repo discovery via PLAIN_DOC_OVERLAY_ROOT
            companion_repo = root / "companion-ui"
            companion_target = companion_repo / "src" / "List.vue"
            companion_target.parent.mkdir(parents=True)
            companion_target.write_text("<template><div>测试</div></template>\n", encoding="utf-8")

            extra = root / "cli-extra.yaml"
            extra.write_text("forbid_corner_quotes: false\nforbidden_common:\n  赋能: 覆盖后的建议\n", encoding="utf-8")

            old_user = os.environ.get("PLAIN_DOC_USER_CONFIG")
            old_overlay = os.environ.get("PLAIN_DOC_OVERLAY_ROOT")
            os.environ["PLAIN_DOC_USER_CONFIG"] = str(user_cfg)
            os.environ.pop("PLAIN_DOC_OVERLAY_ROOT", None)
            try:
                merged, chain = lint_doc.load_merged_rules([nested_target], [extra])
                self.assertEqual(len(chain), 4)
                self.assertIn("CUSTOM_U", merged["whitelist_business"])
                self.assertIn("CORP", merged["whitelist_business"])
                self.assertEqual(merged["forbidden_common"]["内部视图词"], "订单明细")
                self.assertEqual(merged["forbidden_common"]["赋能"], "覆盖后的建议")
                self.assertIs(merged["forbid_corner_quotes"], False)

                os.environ["PLAIN_DOC_OVERLAY_ROOT"] = str(project_repo)
                merged_env, chain_env = lint_doc.load_merged_rules([companion_target], [extra])
                self.assertEqual(len(chain_env), 4)
                self.assertEqual(merged_env["forbidden_common"]["内部视图词"], "订单明细")
            finally:
                if old_user is None:
                    os.environ.pop("PLAIN_DOC_USER_CONFIG", None)
                else:
                    os.environ["PLAIN_DOC_USER_CONFIG"] = old_user
                if old_overlay is None:
                    os.environ.pop("PLAIN_DOC_OVERLAY_ROOT", None)
                else:
                    os.environ["PLAIN_DOC_OVERLAY_ROOT"] = old_overlay


class ErrorRulesE1ToE6Test(unittest.TestCase):
    def setUp(self):
        self.rules = lint_doc.merge_rules([lint_doc.load_yaml(lint_doc.BASE_RULES_PATH, force_builtin=True)])

    def _lint_md(self, content: str, *, profile: str = "business", rules=None, fact_sheet=None):
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "draft.md"
            p.write_text(content, encoding="utf-8")
            doc = lint_doc.read_document(p)
            return lint_doc.lint_document(doc, rules or self.rules, profile=profile, fact_sheet=fact_sheet)

    def test_干净的业务正文包含本次尚未已完成已确认时零误报(self):
        prose = (
            "---\ntitle: 业务说明\n---\n\n"
            "# 季度采购说明\n\n"
            "本次提交已完成初审，尚未到期的申请可随时撤回，已确认的记录自动归档。\n"
            "本轮盘点要求各门店按期核对，审核通过后生成台账，系统支持导出 PDF 和 Excel 报表。\n"
            "如遇网络波动，页面提示“请稍后重试”，提交人可重新提交。\n\n"
            "```sql\nSELECT order_id FROM app_orders WHERE status = 'pending';\n```\n\n"
            "详见[官方说明](https://example.com/api/v1/order_info?orderId=1)。\n"
        )
        findings, _, _ = self._lint_md(prose)
        self.assertEqual(findings, [])

    def test_E1捕获代码库表路径与行内反引号泄露并忽略围栏代码块和链接目标(self):
        md = (
            "请核对 `order_payment_record` 表中的 `customerName` 和 `OrderHandler` 记录。\n"
            "接口地址 `/api/v1/payment` 或临时文件 `/tmp/export.jsonl`，见 `OrderService.java`。\n"
            "筛选参数 `orderId=1` 或状态 `pending|submitted`。\n"
        )
        findings, _, _ = self._lint_md(md)
        e1_tokens = {f.token for f in findings if f.rule == "E1"}
        for expected in (
            "order_payment_record",
            "customerName",
            "OrderHandler",
            "/api/v1/payment",
            "/tmp/export.jsonl",
            "OrderService.java",
            "orderId=1",
            "pending|submitted",
        ):
            self.assertIn(expected, e1_tokens)

    def test_E2按profile白名单与首次定义顺序校验缩写和R1P0代号(self):
        # Unexplained SLA and R1 used before definition -> fail in business
        bad = "先执行 R1 和 SLA 要求，再补充说明第一阶段（R1）与 MD5 算法。\n"
        findings, _, _ = self._lint_md(bad, profile="business")
        e2_tokens = {f.token for f in findings if f.rule == "E2"}
        self.assertIn("R1", e2_tokens)
        self.assertIn("SLA", e2_tokens)

        # Defined on/before first use -> pass!
        good = "先明确服务等级协议（SLA）和第一阶段发布（R1），后续均按 SLA 与 R1 执行。\n"
        findings_good, _, _ = self._lint_md(good, profile="business")
        self.assertEqual([f for f in findings_good if f.rule == "E2"], [])

        # tech-peer allows OAuth2 / RBAC / Redis without expansion
        tech = "系统通过 OAuth2、RBAC 与 HTTPS 保障接口访问安全，热点查询采用 Redis 缓存。\n"
        findings_tech, _, _ = self._lint_md(tech, profile="tech-peer")
        self.assertEqual([f for f in findings_tech if f.severity == "ERROR"], [])

    def test_E3词表禁用词与反过度口语化尊重受保护业务词(self):
        rules = lint_doc.merge_rules(
            [
                self.rules,
                {
                    "protected_terms": ["请稍后重试", "提交人"],
                    "forbid_casual_variants": {"请重试": "请使用“请稍后重试”", "填报者": "请保留“提交人”"},
                    "forbidden_common": {"内部视图词": "业务分类"},
                },
            ]
        )
        text = (
            "请稍后重试操作，不要提醒用户请重试。\n"
            "提交人登记后，禁止改叫填报者。\n"
            "这里出现内部视图词与悲观锁，还有赋能和幂等。\n"
        )
        findings, _, _ = self._lint_md(text, profile="business", rules=rules)
        e3_tokens = [f.token for f in findings if f.rule == "E3"]
        self.assertIn("请重试", e3_tokens)
        self.assertEqual(e3_tokens.count("请重试"), 1)  # 请稍后重试 is protected!
        self.assertIn("填报者", e3_tokens)
        self.assertIn("内部视图词", e3_tokens)
        self.assertIn("悲观锁", e3_tokens)
        self.assertIn("赋能", e3_tokens)
        self.assertIn("幂等", e3_tokens)

        # tech-peer allows 悲观锁 (forbidden_business) while still blocking 内部视图词 (forbidden_common)
        findings_tp, _, _ = self._lint_md("此处使用悲观锁，但禁止内部视图词。\n", profile="tech-peer", rules=rules)
        tp_tokens = {f.token for f in findings_tp if f.rule == "E3"}
        self.assertIn("内部视图词", tp_tokens)
        self.assertNotIn("悲观锁", tp_tokens)

    def test_E4捕获Agent日志与占位且E5捕获直角引号并支持关闭开关(self):
        md = "本轮修改已通过全部单测，退出码 0，ESLint 无异常。TODO 待确认【待补截图】，切到「草稿」。\n"
        findings, _, _ = self._lint_md(md)
        e4_tokens = {f.token for f in findings if f.rule == "E4"}
        self.assertIn("本轮修改", e4_tokens)
        self.assertIn("单测", e4_tokens)
        self.assertIn("退出码", e4_tokens)
        self.assertIn("ESLint", e4_tokens)
        self.assertIn("TODO", e4_tokens)
        self.assertIn("待确认", e4_tokens)
        self.assertIn("【待补截图】", e4_tokens)
        self.assertTrue(any(f.rule == "E5" for f in findings))

        rules_allow_corner = lint_doc.merge_rules([self.rules, {"forbid_corner_quotes": False}])
        findings_ok, _, _ = self._lint_md("请切换到「草稿」页签查看。\n", rules=rules_allow_corner)
        self.assertFalse(any(f.rule == "E5" for f in findings_ok))

    def test_E6保真检查拦截删表丢项丢数字与篇幅缩水(self):
        with tempfile.TemporaryDirectory() as td:
            fs_path = Path(td) / "fact_sheet.md"
            fs_path.write_text(
                "---\n"
                "required_tables: 2\n"
                "must_keep_numbers: [1250, 8, 60]\n"
                "---\n\n"
                "## 背景与目标\n"
                "本说明覆盖仓储系统季度采购与入库登记的业务规则、角色权限和核对要求，面向各门店采购专员和审核负责人，确保上线后业务流程清晰可核查。\n\n"
                "## 必含条目\n"
                "- [F01] 采购专员按季度导出各门店采购明细并核对异常单据\n"
                "- [F02] 驳回草稿时通过站内消息提醒提交人补充材料\n",
                encoding="utf-8",
            )
            fs = lint_doc.parse_fact_sheet(fs_path)

            # Collapsed draft: only 1 table, missing F02, missing number 60, short length
            bad_draft = (
                "# 说明\n\n"
                "采购专员按季度导出各门店采购明细，涉及 8 家门店共 1250 笔订单。\n\n"
                "| 列一 | 列二 |\n| --- | --- |\n| 甲 | 乙 |\n"
            )
            findings, fidelity, _ = self._lint_md(bad_draft, fact_sheet=fs)
            e6_msgs = [f.message for f in findings if f.rule == "E6"]
            self.assertTrue(any("数据表数量不足" in m for m in e6_msgs))
            self.assertTrue(any("F02" in m for m in e6_msgs))
            self.assertTrue(any("60" in m for m in e6_msgs))
            self.assertTrue(any("篇幅缩水" in m for m in e6_msgs))
            self.assertEqual(fidelity.missing_items, ["F02"])
            self.assertEqual(fidelity.missing_numbers, ["60"])

            # Complete draft: 2 tables, both F01 & F02 covered, all numbers preserved, enough CJK
            good_draft = (
                "# 季度采购规则说明\n\n"
                "本说明面向各门店采购专员和审核负责人，明确仓储系统季度采购、入库登记以及草稿驳回提醒的完整业务规则和核对口径，便于上线后逐项核验。\n\n"
                "采购专员可以按季度导出各门店采购明细并核对异常单据，范围覆盖 8 家门店共计 1,250 笔订单，备注最长保留 60 字。\n"
                "审核人员驳回草稿时，系统会通过站内消息提醒提交人补充材料，提交人修改后可重新提交。\n\n"
                "| 角色 | 职责 |\n| --- | --- |\n| 采购专员 | 录入并提交 |\n\n"
                "| 环节 | 结果 |\n| --- | --- |\n| 审核驳回 | 退回草稿并提醒提交人 |\n"
            )
            findings_ok, fidelity_ok, _ = self._lint_md(good_draft, fact_sheet=fs)
            self.assertEqual([f for f in findings_ok if f.severity == "ERROR"], [])
            self.assertEqual(fidelity_ok.required_items_covered, 2)
            self.assertEqual(fidelity_ok.must_keep_preserved, 3)


class WarningRulesW1ToW7Test(unittest.TestCase):
    def setUp(self):
        self.rules = lint_doc.merge_rules([lint_doc.load_yaml(lint_doc.BASE_RULES_PATH, force_builtin=True)])

    def test_W1至W7全部触发且退出码仍为0(self):
        with tempfile.TemporaryDirectory() as td:
            fs_path = Path(td) / "fact_sheet.md"
            fs_path.write_text(
                "---\nrequired_tables: 0\nmust_keep_numbers: [10]\n---\n"
                "## 必含条目\n- [F01] 每日统计汇总\n",
                encoding="utf-8",
            )
            draft_path = Path(td) / "warn.md"
            draft_path.write_text(
                "一二三四五六七八九十一二三四五六七八九十一二三四五六七八九十一二三四五六七八九十。\n"
                "系统每日对申报单进行汇总统计，通过人工复核的方式确认结果，由业务部门构成。\n"
                "这是一条关于门店季度采购的审核的流程的说明，每日统计汇总覆盖 10 个门店。\n"
                "需要注意的是，单笔超过 300 元以上的申请需复核，实际新增了 99 项未核验指标，具体以实际为准。\n",
                encoding="utf-8",
            )
            with redirect_stdout(io.StringIO()) as buf:
                rc = lint_doc.main(
                    [
                        str(draft_path),
                        "--no-discover",
                        "--fact-sheet",
                        str(fs_path),
                        "--json",
                    ]
                )
            self.assertEqual(rc, 0)
            payload = json.loads(buf.getvalue())
            self.assertEqual(payload[0]["errors"], 0)

            doc = lint_doc.read_document(draft_path)
            fs = lint_doc.parse_fact_sheet(fs_path)
            findings, _, _ = lint_doc.lint_document(doc, self.rules, fact_sheet=fs)
            warn_rules = {f.rule for f in findings if f.severity == "WARNING"}
            self.assertEqual(warn_rules, {"W1", "W2", "W3", "W4", "W5", "W6", "W7"})
            self.assertEqual([f for f in findings if f.severity == "ERROR"], [])

            # Also verify >75 CJK sentence (with short clauses separated by commas) triggers W1
            long_sent_p = Path(td) / "long_sent.md"
            long_sent_p.write_text(
                "一二三四五六七八九十，一二三四五六七八九十，一二三四五六七八九十，一二三四五六七八九十，"
                "一二三四五六七八九十，一二三四五六七八九十，一二三四五六七八九十，一二三四五六七八九十。\n",
                encoding="utf-8",
            )
            ls_findings, _, _ = lint_doc.lint_document(lint_doc.read_document(long_sent_p), self.rules)
            self.assertTrue(any(f.rule == "W1" and "单句过长" in f.message for f in ls_findings))

    def test_W6写明含或不含时不误报(self):
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "ok.md"
            p.write_text("单笔 300 元以上（含）需审核，3 天以下（不含）免填原因。\n", encoding="utf-8")
            doc = lint_doc.read_document(p)
            findings, _, _ = lint_doc.lint_document(doc, self.rules)
            self.assertFalse(any(f.rule == "W6" for f in findings))

    def test_E4拦截AI元免责与W7拦截中英文防御性免责和铺垫且清晰边界陈述零误报(self):
        with tempfile.TemporaryDirectory() as td:
            # 1) Blatant AI meta-disclaimers -> E4 ERROR
            ai_meta = Path(td) / "ai_meta.md"
            ai_meta.write_text(
                "作为人工智能，我无法访问实时数据。\n"
                "作为AI，截至我的知识截止日期暂无最新记录。\n"
                "As an AI language model, my knowledge cutoff limits this answer.\n"
                "As an AI, I cannot provide legal advice on contract terms.\n",
                encoding="utf-8",
            )
            e4_findings, _, _ = lint_doc.lint_document(lint_doc.read_document(ai_meta), self.rules)
            e4_hits = [f for f in e4_findings if f.rule == "E4"]
            self.assertGreaterEqual(len(e4_hits), 6)
            self.assertTrue(all(f.severity == "ERROR" for f in e4_hits))

            # 2) CYA disclaimers & throat-clearing (CN + EN) -> W7 WARNING (0 ERROR)
            cya_p = Path(td) / "cya.md"
            cya_p.write_text(
                "本说明仅供参考，不构成任何承诺或保证。\n"
                "具体方案请以实际情况为准，视具体情况而定，不代表最终结果。\n"
                "需要说明的是，请务必注意，最终效果仍需结合实际业务场景，请咨询专业律师。\n"
                "It's important to note that results may vary and depend on setup.\n"
                "Please note that this guide is for reference only and does not constitute legal advice.\n"
                "Ultimately, the best option depends on your specific environment.\n",
                encoding="utf-8",
            )
            w7_findings, _, _ = lint_doc.lint_document(lint_doc.read_document(cya_p), self.rules)
            self.assertEqual([f for f in w7_findings if f.severity == "ERROR"], [])
            w7_tokens = [f.token for f in w7_findings if f.rule == "W7"]
            for expected in (
                "仅供参考",
                "不构成任何承诺或保证",
                "具体方案请以实际情况为准",
                "视具体情况而定",
                "不代表最终结果",
                "需要说明的是",
                "请务必注意",
                "最终效果仍需结合实际业务场景",
                "请咨询专业律师",
                "It's important to note that",
                "results may vary",
                "Please note that",
                "for reference only",
                "does not constitute legal advice",
                "Ultimately, the best",
                "depends on your specific",
            ):
                self.assertIn(expected, w7_tokens)
            # Ensure "It's important to note that" does not double-fire on inner "note that"
            self.assertNotIn("note that", w7_tokens)

            # 3) Clean factual preconditions & concrete boundaries -> 0 ERROR, 0 W7 WARNING
            clean_p = Path(td) / "clean_boundary.md"
            clean_p.write_text(
                "本期不含历史归档迁移，上线时间以评审通过日为准。\n"
                "结算金额以实际入账日为准，最终报销费用以实际发生额为准。\n"
                "系统将历史采购均价作为参考展示在右侧栏，供审核员核对。\n"
                "执行迁移前须先备份数据，请注意核对导出文件完整性。\n"
                "该接口作为AI能力入口统一对外提供检索服务，不构成重复提交。\n"
                "Back up the database before upgrading; this module works as an AI gateway.\n",
                encoding="utf-8",
            )
            clean_findings, _, _ = lint_doc.lint_document(lint_doc.read_document(clean_p), self.rules)
            self.assertEqual([f for f in clean_findings if f.rule in ("E4", "W7")], [])
            self.assertEqual([f for f in clean_findings if f.severity == "ERROR"], [])


class MultiFormatReadersTest(unittest.TestCase):
    def setUp(self):
        self.rules = lint_doc.merge_rules([lint_doc.load_yaml(lint_doc.BASE_RULES_PATH, force_builtin=True)])

    def test_LaTeX跳过导言区与格式参数并校验正文与表格(self):
        tex = (
            "\\documentclass[UTF8]{ctexart}\n"
            "\\graphicspath{{/home/demo/img_dir/}}\n"
            "\\hypersetup{colorlinks=true, pdftitle={操作手册}}\n"
            "\\begin{document}\n"
            "\\section{操作说明}\n"
            "% 注释里的 app_order 不应报错\n"
            "查看地址 \\url{https://example.com/api/order_list}。\n"
            "\\includegraphics[width=\\textwidth]{01_demo_screen.png}\n"
            "\\begin{tabular}{|l|l|}\n"
            "项目 & 说明 \\\\\n"
            "测试表 & 正文含悲观锁与「直角引号」 \\\\\n"
            "\\end{tabular}\n"
            "\\end{document}\n"
        )
        with tempfile.TemporaryDirectory() as td:
            p = Path(td) / "manual.tex"
            p.write_text(tex, encoding="utf-8")
            doc = lint_doc.read_document(p)
            self.assertEqual(doc.table_count, 1)
            findings, _, _ = lint_doc.lint_document(doc, self.rules)
            err_tokens = {f.token for f in findings if f.severity == "ERROR"}
            self.assertNotIn("app_order", err_tokens)
            self.assertNotIn("01_demo_screen.png", err_tokens)
            self.assertNotIn("colorlinks=true", err_tokens)
            self.assertIn("悲观锁", err_tokens)
            self.assertIn("「」", err_tokens)

    def test_Docx与Xlsx与Drawio零依赖读取并检出黑话(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            # .docx
            docx_p = root / "spec.docx"
            _make_minimal_docx(
                docx_p,
                ["专员提交季度采购计划。"],
                tables=[[["模块", "说明"], ["核验", "采用悲观锁并写入 order_log"]]],
            )
            doc = lint_doc.read_document(docx_p)
            self.assertEqual(doc.table_count, 1)
            findings, _, _ = lint_doc.lint_document(doc, self.rules)
            tokens = {f.token for f in findings if f.severity == "ERROR"}
            self.assertIn("悲观锁", tokens)
            self.assertIn("order_log", tokens)

            # .xlsx
            xlsx_p = root / "list.xlsx"
            _make_minimal_xlsx(
                xlsx_p,
                "功能清单",
                [["模块", "功能描述"], ["审核", "通过幂等校验写入数据库"]],
            )
            xdoc = lint_doc.read_document(xlsx_p)
            self.assertEqual(xdoc.table_count, 1)
            xfindings, _, _ = lint_doc.lint_document(xdoc, self.rules)
            self.assertTrue(any(f.token == "幂等" for f in xfindings))

            # .drawio (both uncompressed and deflated+base64 compressed diagram)
            inner_xml = '<mxGraphModel><root><mxCell id="9" value="&lt;div&gt;流式读取导出&lt;/div&gt;"/></root></mxGraphModel>'
            compressor = zlib.compressobj(level=9, wbits=-15)
            compressed = compressor.compress(quote(inner_xml).encode("utf-8")) + compressor.flush()
            b64 = base64.b64encode(compressed).decode("ascii")
            drawio_xml = (
                "<mxfile>"
                '<diagram id="p1" name="Page-1"><mxGraphModel><root>'
                '<mxCell id="2" value="&lt;b&gt;悲观锁&lt;/b&gt;"/>'
                "</root></mxGraphModel></diagram>"
                f'<diagram id="p2" name="Page-2">{b64}</diagram>'
                "</mxfile>"
            )
            drawio_p = root / "flow.drawio"
            drawio_p.write_text(drawio_xml, encoding="utf-8")
            ddoc = lint_doc.read_document(drawio_p)
            dfindings, _, _ = lint_doc.lint_document(ddoc, self.rules)
            dtokens = {f.token for f in dfindings if f.severity == "ERROR"}
            self.assertIn("悲观锁", dtokens)
            self.assertIn("流式读取", dtokens)


class UiCopyAndReviewPacketTest(unittest.TestCase):
    def setUp(self):
        self.rules = lint_doc.merge_rules([lint_doc.load_yaml(lint_doc.BASE_RULES_PATH, force_builtin=True)])

    def test_Vue与TSX前端文案抽取不误报JS标识符且跳过W1W6并输出变更表(self):
        vue_src = (
            "<template>\n"
            "  <div v-if=\"tableData.total > 0\" class=\"order-panel\">\n"
            "    <el-table :data=\"tableData.rows\">\n"
            "      <el-table-column prop=\"customerCode\" label=\"提交人\" />\n"
            "      <el-table-column prop=\"regionId\" label=\"固定列\" />\n"
            "      <template slot-scope=\"scope\">{{ scope.row.summaryList }}</template>\n"
            "    </el-table>\n"
            "    <span>单笔 300 元以上的说明文字超过三十五个字也不会触发长句和边界词警告因为前端界面文案模式故意跳过了长句与边界词</span>\n"
            "  </div>\n"
            "</template>\n"
            "<script>\n"
            "export default {\n"
            "  methods: {\n"
            "    submitForm(orderId) {\n"
            "      const filter_mode = 'pending';\n"
            "      this.$message.error('接口异常');\n"
            "      ElMessage.warning('请稍后重试');\n"
            "      return { emptyText: '「暂无记录」' };\n"
            "    }\n"
            "  }\n"
            "};\n"
            "</script>\n"
        )
        tsx_src = (
            "export function Panel(props: { items: Array<ItemRow> }) {\n"
            "  const orderCount = props.items.length;\n"
            "  return (\n"
            "    <Card title=\"多级表头\">\n"
            "      <Button okText=\"确认提交\">提交人</Button>\n"
            "    </Card>\n"
            "  );\n"
            "}\n"
        )
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            vp = root / "List.vue"
            tp = root / "Panel.tsx"
            vp.write_text(vue_src, encoding="utf-8")
            tp.write_text(tsx_src, encoding="utf-8")

            vdoc = lint_doc.extract_ui_copy(vp)
            vfindings, _, _ = lint_doc.lint_document(vdoc, self.rules, mode="ui-copy")
            verr_tokens = {f.token for f in vfindings if f.severity == "ERROR"}
            # Caught real UI leaks
            self.assertIn("固定列", verr_tokens)
            self.assertIn("接口异常", verr_tokens)
            self.assertIn("「」", verr_tokens)
            # Zero JS identifier false positives
            for js_id in ("customerCode", "regionId", "summaryList", "orderId", "filter_mode"):
                self.assertNotIn(js_id, verr_tokens)
            # W1 & W6 skipped in ui-copy mode
            self.assertFalse(any(f.rule in ("W1", "W6") for f in vfindings))

            # TSX check: catches 多级表头, ignores Array<ItemRow> & orderCount
            tdoc = lint_doc.extract_ui_copy(tp)
            tfindings, _, _ = lint_doc.lint_document(tdoc, self.rules, mode="ui-copy")
            terr_tokens = {f.token for f in tfindings if f.severity == "ERROR"}
            self.assertIn("多级表头", terr_tokens)
            self.assertNotIn("ItemRow", terr_tokens)
            self.assertNotIn("orderCount", terr_tokens)

            # Report table formatting
            report = lint_doc.render_ui_copy_report([(vdoc, vfindings)], self.rules["protected_terms"], base_dir=root)
            self.assertIn("### 界面文案变更表", report)
            self.assertIn("OK（受保护业务词）", report)
            self.assertIn("**ERROR [E3]**", report)

    def test_UI文案diff模式仅扫描Git新增修改行(self):
        with tempfile.TemporaryDirectory() as td:
            repo = Path(td)
            subprocess.run(["git", "init", "-q"], cwd=repo, check=True)
            subprocess.run(["git", "config", "user.email", "demo@example.com"], cwd=repo, check=True)
            subprocess.run(["git", "config", "user.name", "Demo"], cwd=repo, check=True)
            vue = repo / "Demo.vue"
            vue.write_text(
                "<template>\n  <div>\n    <el-table-column label=\"固定列\" />\n    <el-table-column label=\"所属部门\" />\n  </div>\n</template>\n",
                encoding="utf-8",
            )
            subprocess.run(["git", "add", "Demo.vue"], cwd=repo, check=True)
            subprocess.run(["git", "commit", "-q", "-m", "init"], cwd=repo, check=True)

            # Modify ONLY line 4 to a clean label; legacy line 3 ("固定列") is untouched -> --diff must PASS!
            vue.write_text(
                "<template>\n  <div>\n    <el-table-column label=\"固定列\" />\n    <el-table-column label=\"提交人\" />\n  </div>\n</template>\n",
                encoding="utf-8",
            )
            with redirect_stdout(io.StringIO()) as buf:
                rc = lint_doc.main(["--mode", "ui-copy", "--diff", "--report", "--no-discover", str(vue)])
            self.assertEqual(rc, 0)
            self.assertIn("OK（受保护业务词）", buf.getvalue())

            # Now introduce a UI jargon error on line 4 -> --diff must FAIL (exit 1)!
            vue.write_text(
                "<template>\n  <div>\n    <el-table-column label=\"固定列\" />\n    <el-table-column label=\"占位符\" />\n  </div>\n</template>\n",
                encoding="utf-8",
            )
            with redirect_stdout(io.StringIO()):
                rc_fail = lint_doc.main(["--mode", "ui-copy", "--diff", "--no-discover", str(vue)])
            self.assertEqual(rc_fail, 1)

    def test_ReviewPacket输出四块且严格不超过60行(self):
        with tempfile.TemporaryDirectory() as td:
            root = Path(td)
            fs_p = root / "fact_sheet.md"
            fs_p.write_text(
                "---\nrequired_tables: 1\nmust_keep_numbers: [8, 60]\n---\n\n"
                "## 必含条目\n"
                "- [F01] 专员导出各门店采购明细\n",
                encoding="utf-8",
            )
            draft_p = root / "doc.md"
            draft_p.write_text(
                "# 季度采购说明\n\n"
                "专员导出各门店采购明细，覆盖 8 家门店，备注限 60 字，支持数据存储与并发修改保护。\n\n"
                "| 角色 | 职责 |\n| --- | --- |\n| 采购专员 | 导出明细 |\n",
                encoding="utf-8",
            )
            review_p = root / "doc.review.md"
            with redirect_stdout(io.StringIO()):
                rc = lint_doc.main(
                    [
                        str(draft_p),
                        "--no-discover",
                        "--fact-sheet",
                        str(fs_p),
                        "--review-out",
                        str(review_p),
                    ]
                )
            self.assertEqual(rc, 0)
            content = review_p.read_text(encoding="utf-8")
            lines = content.splitlines()
            self.assertLessEqual(len(lines), 60)
            self.assertIn("## 1. 事实与指标保真核对", content)
            self.assertIn("## 2. 术语转写台账", content)
            self.assertIn("## 3. 校验器汇总", content)
            self.assertIn("## 4. 人工复核焦点", content)
            self.assertIn("1/1", content)
            self.assertIn("PASS（0 ERROR）", content)

    def test_安全路径模式下从临时目录子进程调用CLI正常运行(self):
        script = (PLAIN_DOC_SCRIPTS / "lint_doc.py").resolve()
        with tempfile.TemporaryDirectory() as td:
            draft = Path(td) / "clean.md"
            draft.write_text("# 使用说明\n\n本次申请已完成初审，支持导出 PDF 报表。\n", encoding="utf-8")
            proc = subprocess.run(
                [sys.executable, "-P", str(script), str(draft), "--no-discover", "--json"],
                cwd=tempfile.gettempdir(),
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
                check=False,
            )
            self.assertEqual(proc.returncode, 0, msg=proc.stderr)
            payload = json.loads(proc.stdout)
            self.assertEqual(len(payload), 1)
            self.assertEqual(payload[0]["errors"], 0)
            self.assertIn(str(lint_doc.BASE_RULES_PATH), payload[0]["overlays"])


if __name__ == "__main__":
    unittest.main()
