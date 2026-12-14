---
name: plain-doc
description: Draft, revise, or lint plain-Chinese external documents and frontend UI copy without engineering jargon, raw code identifiers, or AI prose tics. Use for (1) business deliverables (需求说明、操作手册、功能清单、汇报、周报/工时), (2) tech-peer external docs (跨系统接口方案、变更说明、技术与安全评审材料，面向外部或跨团队技术对接人), or (3) frontend UI copy checks in .vue/.js/.ts/.tsx files. Skip pure internal engineering docs (AGENTS.md, CONTEXT.md, adr/, design/).
---

# Plain-Doc

Produce accurate, readable Chinese prose tailored to the actual reader by separating source inspection from drafting through a **Clean-Room** boundary, then verifying with deterministic linting and a compact Review Packet.

## 1. Choose Profile & Resolve Overlays

| Mode / Profile | Audience | Scope |
| --- | --- | --- |
| `business` *(default)* | 主管、业务部门、非技术客户、最终用户、评审专家 | 需求说明书、功能清单、操作手册、汇报、工时/周报 |
| `tech-peer` | 外部或跨团队技术对接人、研发/运维、安全评审 | 跨系统接口方案、变更与迁移说明、技术评审材料（允许业界标准协议与技术名，拦截内部代码与私有造词） |
| `ui-copy` | 前端界面最终用户 | `.vue` / `.js` / `.ts` / `.tsx` 中的用户可见文案（标签、标题、占位、弹窗、提示） |

Pure internal engineering docs (`AGENTS.md`, `CONTEXT.md`, `adr/*`, `design/*`) are exempt.

**Overlay chain** (auto-merged in order by `scripts/lint_doc.py`):
`references/base_rules.yaml` → `~/.config/plain-doc/glossary.yaml` (if present) → `<project>/.plain-doc/glossary.yaml` (walked up from target/cwd, or resolved via env `PLAIN_DOC_OVERLAY_ROOT` for companion repos) → optional `--glossary <path>`.

Golden exemplars live in `<project>/.plain-doc/exemplars/<profile>/` (pick up to 3 files matching the target doc type).

---

## 2. Document Workflow (`business` & `tech-peer`)

Execute all three stages in order. Never skip the Clean-Room boundary when drafting from code or engineering specs.

### Stage 1: Fact Extraction (Dirty Context)

Read the authoritative source code, `CONTEXT.md`, legacy docs, or raw notes and distill them into a scratch `fact_sheet.md` (place in scratch or alongside working files; never ship to customers).

Use this exact schema in `fact_sheet.md`:

```markdown
---
profile: business
required_tables: 2
must_keep_numbers: [1250, 8, 60]
---

## 背景与目标
- （用业务语言写清起因、范围与预期结果）

## 必含条目
- [F01] （每条对应一个必须保留的业务规则、角色动作或验收结果）
- [F02] ...

## 角色、规则与影响
- （按角色与业务动作逐项记录；数据表结构与核心列在此列出）

## 待确认与边界
- （列出代码推断项、有意省略范围、需业务/客户拍板的事项）
```

**Stage 1 completion criterion**: Every source fact, table requirement, and concrete number is captured in plain Chinese with zero raw code/DB/path identifiers and zero internal DDD jargon; `## 必含条目`, `required_tables`, and `must_keep_numbers` are complete.

### Stage 2: Clean-Room Drafting (Isolated Context)

Spawn a fresh subagent (or instruct the user to open a fresh chat if the host lacks subagents) to write the deliverable from scratch.

Pass **only** these inputs to the Clean-Room drafter:
1. `fact_sheet.md`
2. The active `glossary.yaml` (merged view or file paths)
3. Up to 3 exemplars from `.plain-doc/exemplars/<profile>/`

**Clean-Room boundary**: Draft strictly from `fact_sheet.md`, the glossary, and the exemplars. Do not read repository source code, `AGENTS.md`, `CONTEXT.md`, or dirty legacy docs during Stage 2.

Drafting requirements:
- Match the register, structure, and rhythm of the exemplars.
- Account for every `[F##]` item, every required table, and every number in `must_keep_numbers`; omit unverified facts rather than inventing numbers.
- Keep all `protected_terms` verbatim; define any non-whitelist acronym on first use (`中文全称（ACRONYM）`).
- State facts, preconditions, and scope exclusions directly (e.g., “本期不含历史数据迁移”“执行前须先备份”), omitting throat-clearing lead-ins and defensive disclaimers; place unverified assumptions and open scope decisions in Review Packet Block 4 instead of hedging in prose.

### Stage 3: Deterministic Lint & Review Packet

Run the linter from the skill directory:

```bash
python3 <skill_dir>/scripts/lint_doc.py <draft> \
  --profile <business|tech-peer> \
  --fact-sheet <fact_sheet.md> \
  --review-out <draft-stem>.review.md
```

- **Exit `1` (`ERROR`)**: Fix **only** the flagged `ERROR` lines (E1–E6) and re-run. Stop after at most **2** auto-rewrite loops; if any `ERROR` remains, report the exact unresolved lines to the user.
- **Exit `0` (`WARNING` only)**: Leave `WARNING`s (W1–W7) for human judgement unless clearly awkward; never blind-rewrite prose to chase zero warnings.
- **Complete the Review Packet** (`<draft-stem>.review.md`, hard cap ≤60 lines):
  - Append any Stage 2 novel term translations to Block 2 (`Stage 2 新增 → 建议入库？`).
  - Replace the 3 placeholder slots in Block 4 (`人工复核焦点`) with concrete items: (1) unverified assumption inferred from code, (2) intentional scope boundary / omission, (3) open decision requiring sign-off.
- **Deliver**: Present the finished draft plus a concise terminal summary pointing to `<draft-stem>.review.md`. Keep `fact_sheet.md` and `*.review.md` internal—never ship either to customers.

---

## 3. Frontend UI-Copy Mode (`ui-copy`)

In `.vue` / `.js` / `.ts` / `.tsx` tasks, code symbols and UI labels coexist in one file, so skip Clean-Room splitting and run scoped UI-copy linting after edits:

```bash
python3 <skill_dir>/scripts/lint_doc.py --mode ui-copy --diff --report [files...]
```

- Without `[files...]`, `--diff` scans all modified/untracked frontend files in the current Git repository.
- Fix every `ERROR` in user-visible UI strings while keeping `protected_terms` verbatim and leaving JS/API identifiers untouched.
- Re-run until exit `0`, then include the emitted `界面文案变更表` in your final response for quick human review.
