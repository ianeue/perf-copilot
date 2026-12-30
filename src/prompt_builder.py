"""提示词组装器与本地 Markdown 预览渲染器（深度对齐公司真实绩效表结构与历史写作风格）。"""

from __future__ import annotations

import json
import re
from datetime import datetime
from pathlib import Path

from src.api_client import PerfForm, PlanDraft, ReviewDraft
from src.git_collector import GitCollectionResult

_HTML_COMMENT_RE = re.compile(r"<!--.*?-->", re.DOTALL)


def load_notes(notes_path: Path) -> str:
    """读取可选的 notes.md 手动补充内容（自动忽略 HTML 注释与未修改的示例占位行）。"""
    if not notes_path.is_file():
        return ""
    raw = notes_path.read_text(encoding="utf-8")
    without_comments = _HTML_COMMENT_RE.sub("", raw)
    meaningful_lines: list[str] = []
    for line in without_comments.splitlines():
        stripped = line.strip()
        if not stripped or stripped.startswith(">"):
            continue
        if stripped.startswith("- 示例：") or stripped.startswith("- 示例:"):
            continue
        meaningful_lines.append(line.rstrip())
    # 若仅剩 Markdown 标题没有任何实质条目，则视为空
    has_content = any(not ln.strip().startswith("#") for ln in meaningful_lines)
    if not has_content:
        return ""
    return "\n".join(meaningful_lines).strip()


def _format_form_for_prompt(form: PerfForm, *, include_history_eval: bool = False) -> str:
    lines: list[str] = [
        f"- 考核表 ID：{form.form_id}",
        f"- 考核月份：{form.month}",
        f"- 标题：{form.title}",
        f"- 员工 / 部门 / 岗位：{form.employee_name or '未填'} / {form.department or '未填'} / {form.job_title or '未填'}",
        "- 正向绩效指标明细（KPI核心指标 + 其他事项，权重合计 100%）：",
    ]
    for idx, item in enumerate(form.items, start=1):
        lines.append(
            f"  {idx}. [{item.item_id}]（分类：{item.category or 'KPI核心指标'} | 权重：{item.weight:g}%）{item.title}"
        )
        if item.target_metric:
            indented = "\n       ".join(item.target_metric.splitlines())
            lines.append(f"     - 考核标准（AssessmentCriteria）：\n       {indented}")
        elif item.description:
            lines.append(f"     - 目标说明：{item.description}")
        if item.self_score is not None:
            approver_part = f" | 上级评分：{item.approver_score:g}" if item.approver_score is not None else ""
            lines.append(f"     - 历史自评分参考：{item.self_score:g} / {item.weight:g}{approver_part}")

    if form.veto_items:
        lines.append("- 否决项（VetoIndex，不计入 100% 正向权重，正常无失职得 0 分）：")
        for v in form.veto_items:
            lines.append(f"  - [{v.item_id}] {v.title}（扣分上限 {v.weight:g}%）：{v.target_metric}")

    if include_history_eval:
        if form.staff_self_evaluate:
            lines.append("- 历史「员工自评（StaffSelfEvaluate）」真实写法参考：")
            for ln in form.staff_self_evaluate.splitlines():
                lines.append(f"    {ln}")
        if form.ach_upgrade_evaluate:
            lines.append("- 历史「改进提升计划（AchUpgradeEvaluate）」真实写法参考：")
            for ln in form.ach_upgrade_evaluate.splitlines():
                lines.append(f"    {ln}")

    return "\n".join(lines)


def _format_history_examples(history_forms: list[PerfForm] | None) -> str:
    if not history_forms:
        return "（无额外历史月份范例）"
    blocks: list[str] = []
    for f in history_forms:
        blocks.append(f"### 历史月份：{f.month}（{f.title}）")
        blocks.append(_format_form_for_prompt(f, include_history_eval=True))
    return "\n\n".join(blocks)


def build_review_prompt(
    form: PerfForm,
    git_result: GitCollectionResult,
    notes_text: str,
    history_examples: list[PerfForm] | None = None,
) -> str:
    """组装「当月绩效自评草稿」提示词（严格对齐公司小程序考核表与历史写作风格）。"""
    schema_str = json.dumps(ReviewDraft.model_json_schema(), ensure_ascii=False, indent=2)
    notes_block = notes_text if notes_text else "（无额外手动补充说明）"
    history_block = _format_history_examples(history_examples)

    return f"""你是一名资深技术团队的绩效写作助手，请根据以下真实素材，为工程师生成 **完全贴合公司微信小程序真实格式、客观务实、有真实提交依据** 的「当月绩效自评草稿」。

## 严格要求
1. **严格基于事实**：结合【当月已有绩效目标】、【本月 Git 提交记录】与【手动补充备注】逐项对照写作；严禁编造未发生过的线上数据或虚假模块；若某项考核标准在 Git 和备注中缺乏明确证据，请客观标注“待本人补充确认”。
2. **逐项对齐 `item_id` 与分值口径**：
   - `items` 数组必须完整覆盖当月考核表中的每一项正向指标（`item_id`、`title`、`weight` 与原表一致）。
   - **评分口径（极其重要）**：公司小程序采用 **权重满分制**——每项 `self_score` 必须在 `0 ~ weight` 之间（例如权重 90 的 KPI 项，建议自评 75~86；权重 10 的其他事项，建议自评 8~10；总和为本月总自评分）。
3. **高度贴合历史自评文风**：
   - `staff_self_evaluate` 必须生成可直接复制进小程序「员工自评」输入框的完整文本，参考【历史月份真实写法范例】的分条结构（例如开头一句总览 + `1. 模块名：...` `2. 模块名：...`），简洁硬核、不写空话套话。
   - `ach_upgrade_evaluate` 必须生成可直接复制进小程序「绩效改进/提升计划」输入框的 2~3 条务实改进点（`1. ...` `2. ...`）。
4. **识别目标外产出**：若 Git 提交或备注中存在原目标之外的重要产出，请归纳到 `unmatched_work` 中。
5. **纯 JSON 输出且无需调用工具**：所有所需真实素材已完整附在下方，请勿调用任何外部工具或读取本地文件；你必须**只输出一个合法 JSON 对象**，不要包含任何解释性文字或 Markdown 包裹，并严格满足下方 JSON Schema。

---

## 一、当月已有绩效目标（来自公司小程序考核表）
{_format_form_for_prompt(form, include_history_eval=False)}

---

## 二、公司历史月份真实自评写法范例（请严格学习该风格与颗粒度）
{history_block}

---

## 三、本月本地 Git 仓库提交记录
{git_result.format_for_prompt()}

---

## 四、手动补充备注（notes.md）
{notes_block}

---

## 五、必须严格遵守的输出 JSON Schema
```json
{schema_str}
```

请直接输出最终 JSON（`month` 必须为 `{form.month}`，`form_id` 必须为 `{form.form_id}`）：
"""


def build_plan_prompt(
    template_form: PerfForm,
    target_month: str,
    git_result: GitCollectionResult,
    notes_text: str,
    current_review: ReviewDraft | None = None,
    history_examples: list[PerfForm] | None = None,
) -> str:
    """组装「下月绩效目标草稿」提示词（严格沿用公司小程序 KPI/其他事项/否决项真实模板格式）。"""
    schema_str = json.dumps(PlanDraft.model_json_schema(), ensure_ascii=False, indent=2)
    notes_block = notes_text if notes_text else "（无额外手动补充说明）"
    history_block = _format_history_examples(history_examples)

    review_context = "（未提供当月自评草稿）"
    if current_review is not None:
        review_lines = [f"- 当月总结：{current_review.summary}"]
        if current_review.ach_upgrade_evaluate:
            review_lines.append(f"- 当月改进计划：\n{current_review.ach_upgrade_evaluate}")
        elif current_review.risks_and_improvements:
            review_lines.append("- 当月遗留/改进项：")
            for r in current_review.risks_and_improvements:
                review_lines.append(f"  - {r}")
        review_context = "\n".join(review_lines)

    target_mon_num = int(target_month.split("-")[1])

    return f"""你是一名资深研发工程师的绩效规划助手，请严格参考公司小程序【历史/当月绩效表真实模板】，结合近期 Git 开发进展与手动补充重点，为工程师起草 **{target_month}** 的「下月绩效目标草稿」。

## 严格要求（必须完全贴合公司小程序真实格式！）
1. **严格沿用公司表格结构**：
   - 参考【历史/当月绩效表模板】的板块拆分：
     - `KPI核心指标`（1~2 项，权重通常合计 **90%**，例如 `title: "MES系统开发"`、`weight: 90`；或按实际业务模块拆成 1~2 项合计 90%）
     - `其他事项`（固定保留 1 项：`title: "上级交办工作及其他事项完成情况"`、`target_metric: "上级交办的其他事项。"`、`weight: 10`）
   - `items` 所有项的 `weight` **总和必须严格等于 100**！
   - `veto_items` 沿用历史否决项（如 `[{{"IndexName": "工作失职造成公司损失", "AssessmentCriteria": "因个人开发问题,造成项目延迟完成。", "IndexWeight": "100"}}]`）。
2. **严格沿用公司「考核标准（AssessmentCriteria）」的简洁紧凑风格**：
   - KPI 项的 `target_metric` **必须严格模仿历史考核表的真实颗粒度与字数**：
     - 共 **3~4 条**，使用中文序号 `1、`、`2、`、`3、`、`4、` 分行；
     - **字数硬性控制**：每条正文严格控制在 **25~50 字** 以内，概括到核心模块/关键里程碑即可，**禁止用长括号罗列细碎子功能点**（防止写得太细导致验收时被逐点扣分）；
     - **扣分规则**：每条末尾注明 `预计完成时间 X月X日 未达成扣X分`，且 **3~4 条未达成扣分总和严格等于 30 分**（如 `10+10+5+5` 或 `10+10+10`）；
     - **时间节点**：默认集中在 {target_mon_num} 月末（如 `{target_mon_num}月31日` 或 `{target_mon_num}月28日`），仅对有明确前置依赖的事项设 1 个月中节点。
   - 格式示范（仅参考简洁字数与句式，内容必须基于真实 Git 进展与备注）：
     `1、储运协同、品质协同同外部系统真接口联调与异常验证 预计完成时间 {target_mon_num}月20日 未达成扣10分\\n2、PDA 端与 PC 端核心流程试运行优化及缺陷修复 预计完成时间 {target_mon_num}月31日 未达成扣10分\\n3、自动化设备现场工况联调对接与扩展适配 预计完成时间 {target_mon_num}月31日 未达成扣5分\\n4、核心模块集成回归测试与设计文档同步更新 预计完成时间 {target_mon_num}月31日 未达成扣5分`
3. **承接真实项目进展**：
   - 紧密衔接【近期 Git 提交记录】中正在开发的真实系统/模块（例如储运协同、品质协同、PDA、自动化设备对接、测试与稳定性等）以及【手动补充备注】中的下月重点方向。
4. **纯 JSON 输出且无需调用工具**：所有所需真实素材已完整附在下方，请勿调用任何外部工具或读取本地文件；你必须**只输出一个合法 JSON 对象**，不要包含任何解释性文字或 Markdown 包裹，并严格满足下方 JSON Schema。

---

## 一、当月/最近一期绩效表模板（主参考）
{_format_form_for_prompt(template_form, include_history_eval=True)}

---

## 二、更多历史月份绩效表参考（延续演进脉络）
{history_block}

---

## 三、近期 Git 工作进展
{git_result.format_for_prompt()}

---

## 四、当月自评上下文与改进项
{review_context}

---

## 五、手动补充备注（notes.md）
{notes_block}

---

## 六、必须严格遵守的输出 JSON Schema
```json
{schema_str}
```

请直接输出最终 JSON（`month` 必须为 `{target_month}`，`reference_month` 必须为 `{template_form.month}`，所有 `items[].weight` 之和必须等于 100）：
"""


def render_review_preview_md(
    draft: ReviewDraft,
    form: PerfForm,
    git_result: GitCollectionResult,
) -> str:
    """将当月绩效自评草稿渲染为易读且可直接复制进小程序的 Markdown 预览文件。"""
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    lines: list[str] = [
        f"# {draft.month} 绩效自评草稿预览",
        "",
        f"> 生成时间：{now_str} | 考核表：`{draft.form_id}`（{form.title}）",
        f"> 扫描 Git 提交：{git_result.total_commits} 条 | 建议总自评分：**{draft.weighted_self_score:.1f}**",
        "",
        "## 一、可直接复制到小程序的自评正文",
        "",
        "### 1. 员工自评（StaffSelfEvaluate）",
        "",
        draft.staff_self_evaluate or draft.summary,
        "",
        "### 2. 改进提升计划（AchUpgradeEvaluate）",
        "",
        draft.ach_upgrade_evaluate
        or ("\n".join(f"{i}. {r}" for i, r in enumerate(draft.risks_and_improvements, 1)) or "（无）"),
        "",
        "## 二、分项自评分与完成情况明细",
        "",
        "| 目标ID | 指标名称 | 权重 | 完成度 | 建议自评分 |",
        "| --- | --- | ---: | --- | ---: |",
    ]
    for item in draft.items:
        lines.append(
            f"| `{item.item_id}` | {item.title} | {item.weight:g}% | {item.completion_rate} | {item.self_score:g} |"
        )
    lines.append("")

    for idx, item in enumerate(draft.items, start=1):
        lines.extend(
            [
                f"### {idx}. {item.title}（`{item.item_id}`，权重 {item.weight:g}%）",
                "",
                f"- **完成度**：{item.completion_rate}",
                f"- **建议自评分**：{item.self_score:g}（满分 {item.weight:g}）",
                f"- **实际完成情况**：{item.actual_result}",
                f"- **自评说明**：{item.self_comment}",
            ]
        )
        if item.evidence:
            lines.append("- **支撑依据**：")
            for ev in item.evidence:
                lines.append(f"  - {ev}")
        lines.append("")

    if draft.highlights:
        lines.append("## 三、本月核心亮点")
        lines.append("")
        for h in draft.highlights:
            lines.append(f"- {h}")
        lines.append("")

    if draft.unmatched_work:
        lines.append("## 四、原目标外额外产出（供补充参考）")
        lines.append("")
        for u in draft.unmatched_work:
            lines.append(f"- {u}")
        lines.append("")

    return "\n".join(lines).strip() + "\n"


def render_plan_preview_md(
    draft: PlanDraft,
    template_form: PerfForm,
    git_result: GitCollectionResult,
) -> str:
    """将下月绩效目标草稿渲染为贴合小程序表格结构的 Markdown 预览文件。"""
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    total_weight = sum(item.weight for item in draft.items)
    lines: list[str] = [
        f"# {draft.month} 下月绩效目标草稿预览",
        "",
        f"> 生成时间：{now_str} | 参考模板：`{template_form.form_id}`（{draft.reference_month}）",
        f"> 参考近期 Git 提交：{git_result.total_commits} 条 | 正向指标数：{len(draft.items)} | 总权重：**{total_weight:g}%**",
        "",
        "## 一、下月工作重心概述",
        "",
        draft.summary,
        "",
        "## 二、可直接填入小程序的考核指标表",
        "",
        "| 序号 | 分类 | 指标名称（IndexName） | 权重 | 预计节点 |",
        "| ---: | --- | --- | ---: | --- |",
    ]
    for idx, item in enumerate(draft.items, start=1):
        lines.append(
            f"| {idx} | {item.category} | {item.title} | {item.weight:g}% | {item.planned_deadline} |"
        )
    lines.append("")

    lines.append("## 三、各项考核标准（AssessmentCriteria，可直接复制粘贴）")
    lines.append("")
    for idx, item in enumerate(draft.items, start=1):
        lines.extend(
            [
                f"### {idx}. [{item.category}] {item.title}（权重 {item.weight:g}%）",
                "",
                "**考核标准原文**：",
                "```text",
                item.target_metric,
                "```",
                f"- **实施说明**：{item.description}",
                f"- **预计节点**：{item.planned_deadline}",
            ]
        )
        if item.rationale:
            lines.append(f"- **制定依据**：{item.rationale}")
        lines.append("")

    if draft.veto_items:
        lines.append("## 四、否决项（VetoIndex，沿用模板）")
        lines.append("")
        for v in draft.veto_items:
            lines.append(
                f"- **{v.get('IndexName', '否决项')}**（权重 {v.get('IndexWeight', 100)}%）：{v.get('AssessmentCriteria', '')}"
            )
        lines.append("")

    return "\n".join(lines).strip() + "\n"
