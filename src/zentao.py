"""禅道 Bug 导出文件解析模块（纯标准库支持 .csv / 无后缀 csv / .xlsx 与目录批量合并）。

特点：
1. 自动按文件头魔数识别 CSV 与 XLSX，不依赖文件扩展名（兼容禅道导出未填文件名时生成的无后缀 `csv` 文件）。
2. 自动兼容 UTF-8-SIG / UTF-8 / GB18030 编码及多行带换行的 `重现步骤` 字段。
3. 自动清洗禅道特有的 `(#28)` / `(#783)` 编号后缀、空模块 `"0"` 与空日期 `"0000-00-00"`。
4. 按测试人员姓名将每条 Bug 拆解为精确日期的事件（创建提报 / 关闭回归 / 复测修改），支持整目录多月文件合并去重。
"""

from __future__ import annotations

import csv
import io
import re
import xml.etree.ElementTree as ET
import zipfile
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any, Literal

from pydantic import BaseModel, Field

from src.config import infer_project_name_from_repo

_ZENTAO_ID_SUFFIX_RE = re.compile(r"\s*\(#[^)]+\)\s*$")
_ISO_DATE_RE = re.compile(r"(20\d{2})[-/年.](\d{1,2})[-/月.](\d{1,2})")
_COL_LETTERS_RE = re.compile(r"^([A-Za-z]+)")

_FIELD_ALIASES: dict[str, tuple[str, ...]] = {
    "bug_id": ("bug编号", "编号", "id", "bugid", "bug_id"),
    "product": ("所属产品", "产品", "product"),
    "module": ("所属模块", "模块", "module"),
    "project": ("所属项目", "项目", "project"),
    "title": ("bug标题", "标题", "title"),
    "status": ("bug状态", "状态", "status"),
    "severity": ("严重程度", "severity"),
    "created_by": ("由谁创建", "创建者", "创建人", "openedby", "opened_by", "createdby"),
    "created_date": ("创建日期", "创建时间", "openeddate", "opened_date", "createddate"),
    "closed_by": ("由谁关闭", "关闭者", "关闭人", "closedby", "closed_by"),
    "closed_date": ("关闭日期", "关闭时间", "closeddate", "closed_date"),
    "resolved_by": ("解决者", "由谁解决", "resolvedby", "resolved_by"),
    "resolved_date": ("解决日期", "解决时间", "resolveddate", "resolved_date"),
    "last_edited_by": ("最后修改者", "修改者", "lasteditedby", "last_edited_by"),
    "last_edited_date": ("修改日期", "最后修改日期", "lastediteddate", "last_edited_date"),
    "activated_count": ("激活次数", "activatedcount", "activated_count"),
}


class ZentaoBugEvent(BaseModel):
    """单条禅道 Bug 在某一天产生的工作事件（提报 / 回归关闭 / 复测修改）。"""

    bug_id: str = ""
    event_date: str  # YYYY-MM-DD
    action: Literal["created", "closed", "edited"] = "created"
    actor: str = ""
    project_name: str = ""
    product_name: str = ""
    module_name: str = ""
    title: str = ""
    status: str = ""


class ZentaoCollectionResult(BaseModel):
    """禅道导出数据加载与按日归组结果。"""

    source_label: str = ""
    files_loaded: int = 0
    total_rows: int = 0
    matched_user: str = ""
    events: list[ZentaoBugEvent] = Field(default_factory=list)
    events_by_date: dict[str, list[ZentaoBugEvent]] = Field(default_factory=dict)
    warning: str = ""

    @property
    def total_events(self) -> int:
        return len(self.events)

    @property
    def covered_days(self) -> int:
        return len(self.events_by_date)


def clean_zentao_label(raw: Any) -> str:
    """清洗禅道导出值：去掉 `(#28)` / `(#trunk)` 编号后缀，过滤空占位 `0` / `-`。"""
    if raw is None:
        return ""
    text = str(raw).strip()
    if not text or text in ("0", "-", "/", "无", "None", "null"):
        return ""
    cleaned = _ZENTAO_ID_SUFFIX_RE.sub("", text).strip()
    if cleaned.startswith("/"):
        cleaned = cleaned.lstrip("/").strip()
    return "" if cleaned in ("0", "-") else cleaned


def parse_zentao_date(raw: Any) -> str | None:
    """解析禅道日期字段（支持 YYYY-MM-DD / YYYY/MM/DD / Excel 序列日期），过滤 0000-00-00。"""
    if raw is None:
        return None
    text = str(raw).strip()
    if not text or text.startswith(("0000", "0001", "1900")):
        return None

    m = _ISO_DATE_RE.search(text)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3))).isoformat()
        except ValueError:
            return None

    # 兼容 Excel 导出的序列日期数字（如 46386 或 46386.5）
    try:
        num = float(text)
        if 35000 <= num <= 65000:
            base = datetime(1899, 12, 30) + timedelta(days=int(num))
            return base.date().isoformat()
    except ValueError:
        pass
    return None


def infer_project_from_zentao(
    product_raw: str,
    project_raw: str = "",
    default_project: str = "MES",
) -> str:
    """根据禅道所属产品/所属项目映射为部门标准工作日志项目名（如 MES管理(#28) -> MES）。"""
    prod = clean_zentao_label(product_raw)
    proj = clean_zentao_label(project_raw)
    for cand in (prod, proj):
        if cand:
            inferred = infer_project_name_from_repo(cand)
            if inferred:
                return inferred
    return default_project


def _col_letters_to_index(letters: str) -> int:
    idx = 0
    for ch in letters.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _read_xlsx_rows(path: Path) -> list[dict[str, str]]:
    """纯标准库读取 .xlsx 第一张工作表为字典列表。"""
    ns_uri = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    ns = {"s": ns_uri}
    rows_matrix: list[list[str]] = []

    with zipfile.ZipFile(path, "r") as zf:
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in zf.namelist():
            sst_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in sst_root.findall("s:si", ns):
                parts = [t.text or "" for t in si.iter(f"{{{ns_uri}}}t")]
                shared_strings.append("".join(parts))

        sheet_candidates = [
            name for name in sorted(zf.namelist()) if name.startswith("xl/worksheets/sheet") and name.endswith(".xml")
        ]
        if not sheet_candidates:
            return []

        sheet_root = ET.fromstring(zf.read(sheet_candidates[0]))
        for row_el in sheet_root.findall(".//s:sheetData/s:row", ns):
            row_vals: list[str] = []
            for cell in row_el.findall("s:c", ns):
                ref = cell.attrib.get("r", "")
                m = _COL_LETTERS_RE.match(ref)
                col_idx = _col_letters_to_index(m.group(1)) if m else len(row_vals)
                while len(row_vals) <= col_idx:
                    row_vals.append("")

                cell_type = cell.attrib.get("t", "")
                if cell_type == "inlineStr":
                    val = "".join(t.text or "" for t in cell.iter(f"{{{ns_uri}}}t"))
                elif cell_type == "s":
                    v_el = cell.find("s:v", ns)
                    s_idx = int(v_el.text) if (v_el is not None and v_el.text and v_el.text.isdigit()) else -1
                    val = shared_strings[s_idx] if 0 <= s_idx < len(shared_strings) else ""
                else:
                    v_el = cell.find("s:v", ns)
                    val = v_el.text if (v_el is not None and v_el.text is not None) else ""
                row_vals[col_idx] = val
            if any(v.strip() for v in row_vals):
                rows_matrix.append(row_vals)

    if len(rows_matrix) < 2:
        return []

    headers = [h.strip() for h in rows_matrix[0]]
    result: list[dict[str, str]] = []
    for r in rows_matrix[1:]:
        row_dict: dict[str, str] = {}
        for i, h in enumerate(headers):
            if not h:
                continue
            row_dict[h] = r[i] if i < len(r) else ""
        result.append(row_dict)
    return result


def _read_csv_rows(path: Path) -> list[dict[str, str]]:
    """自动兼容 UTF-8-SIG / UTF-8 / GB18030 读取禅道 CSV（含多行重现步骤）。"""
    raw_bytes = path.read_bytes()
    text: str | None = None
    for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk"):
        try:
            text = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        text = raw_bytes.decode("utf-8", errors="replace")

    reader = csv.DictReader(io.StringIO(text, newline=""))
    rows: list[dict[str, str]] = []
    for row in reader:
        if not row:
            continue
        cleaned = {str(k).strip(): ("" if v is None else str(v)) for k, v in row.items() if k is not None}
        if any(v.strip() for v in cleaned.values()):
            rows.append(cleaned)
    return rows


def _read_zentao_table_file(path: Path) -> list[dict[str, str]]:
    """根据文件内容魔数自动判断 XLSX 或 CSV，不依赖文件扩展名。"""
    head = path.read_bytes()[:4]
    if head == b"PK\x03\x04":
        return _read_xlsx_rows(path)
    return _read_csv_rows(path)


def _lookup_alias(row_lower: dict[str, str], field_key: str) -> str:
    for alias in _FIELD_ALIASES[field_key]:
        if alias in row_lower:
            val = row_lower[alias].strip()
            if val:
                return val
    return ""


def _actor_matches(actor_raw: str, target_user: str) -> bool:
    actor = clean_zentao_label(actor_raw).lower()
    target = target_user.strip().lower()
    if not actor or not target:
        return False
    return actor == target or target in actor or actor in target


def _discover_zentao_files(source_path: Path) -> list[Path]:
    if source_path.is_file():
        return [source_path]
    if source_path.is_dir():
        files = [
            p
            for p in sorted(source_path.iterdir())
            if p.is_file() and not p.name.startswith((".", "~$"))
        ]
        return files
    return []


def load_zentao_events(
    source_path: Path,
    *,
    start_date: date,
    end_date: date,
    target_user: str = "",
    default_project: str = "MES",
) -> ZentaoCollectionResult:
    """加载单个禅道导出文件或目录中的多份导出，提取日期范围内的测试事件并按天归组。"""
    if not source_path.exists():
        raise FileNotFoundError(f"禅道导出路径不存在: {source_path}")

    files = _discover_zentao_files(source_path)
    if not files:
        return ZentaoCollectionResult(
            source_label=source_path.name,
            warning=f"目录中未找到可读取的禅道导出文件：{source_path}",
        )

    all_rows: list[dict[str, str]] = []
    loaded_files = 0
    warnings: list[str] = []
    for fpath in files:
        try:
            rows = _read_zentao_table_file(fpath)
        except Exception as exc:
            warnings.append(f"跳过无法解析的文件 {fpath.name}: {exc}")
            continue
        if not rows:
            continue
        # 校验至少包含 Bug 标题或创建日期列，避免目录里混入无关文件
        sample_keys = {k.strip().lower() for k in rows[0].keys()}
        has_bug_col = any(a in sample_keys for a in _FIELD_ALIASES["title"]) or any(
            a in sample_keys for a in _FIELD_ALIASES["created_date"]
        )
        if not has_bug_col:
            continue
        all_rows.extend(rows)
        loaded_files += 1

    if not all_rows:
        return ZentaoCollectionResult(
            source_label=source_path.name,
            files_loaded=loaded_files,
            warning="；".join(warnings) if warnings else "未在导出文件中识别到有效的禅道 Bug 记录（缺少 Bug标题/创建日期列）",
        )

    normalized_rows = [{k.strip().lower(): v for k, v in r.items()} for r in all_rows]

    # 若未显式指定用户且导出表中全部记录仅来自单一创建者（最常见的“由我创建”导出），自动识别该测试人员
    effective_user = target_user.strip()
    if not effective_user:
        creators = {
            clean_zentao_label(_lookup_alias(r, "created_by"))
            for r in normalized_rows
            if clean_zentao_label(_lookup_alias(r, "created_by"))
        }
        if len(creators) == 1:
            effective_user = next(iter(creators))

    events: list[ZentaoBugEvent] = []
    seen_keys: set[tuple[str, str, str, str]] = set()

    def _emit(
        *,
        bug_id: str,
        iso_date: str | None,
        action: Literal["created", "closed", "edited"],
        actor: str,
        project_name: str,
        product_name: str,
        module_name: str,
        title: str,
        status: str,
    ) -> None:
        if not iso_date:
            return
        dt = date.fromisoformat(iso_date)
        if dt < start_date or dt > end_date:
            return
        dedup_key = (bug_id or title, iso_date, action, actor)
        if dedup_key in seen_keys:
            return
        seen_keys.add(dedup_key)
        events.append(
            ZentaoBugEvent(
                bug_id=bug_id,
                event_date=iso_date,
                action=action,
                actor=actor,
                project_name=project_name,
                product_name=product_name,
                module_name=module_name,
                title=title,
                status=status,
            )
        )

    for r in normalized_rows:
        bug_id = _lookup_alias(r, "bug_id").lstrip("#")
        product_raw = _lookup_alias(r, "product")
        project_raw = _lookup_alias(r, "project")
        product_name = clean_zentao_label(product_raw)
        module_name = clean_zentao_label(_lookup_alias(r, "module"))
        title = " ".join(_lookup_alias(r, "title").split())
        status = clean_zentao_label(_lookup_alias(r, "status"))
        if not title and not module_name:
            continue

        proj_name = infer_project_from_zentao(product_raw, project_raw, default_project=default_project)

        created_by = clean_zentao_label(_lookup_alias(r, "created_by"))
        created_date = parse_zentao_date(_lookup_alias(r, "created_date"))
        closed_by = clean_zentao_label(_lookup_alias(r, "closed_by"))
        closed_date = parse_zentao_date(_lookup_alias(r, "closed_date"))
        edited_by = clean_zentao_label(_lookup_alias(r, "last_edited_by"))
        edited_date = parse_zentao_date(_lookup_alias(r, "last_edited_date"))

        if effective_user:
            if _actor_matches(created_by, effective_user):
                _emit(
                    bug_id=bug_id,
                    iso_date=created_date,
                    action="created",
                    actor=created_by,
                    project_name=proj_name,
                    product_name=product_name,
                    module_name=module_name,
                    title=title,
                    status=status,
                )
            if _actor_matches(closed_by, effective_user):
                _emit(
                    bug_id=bug_id,
                    iso_date=closed_date,
                    action="closed",
                    actor=closed_by,
                    project_name=proj_name,
                    product_name=product_name,
                    module_name=module_name,
                    title=title,
                    status=status,
                )
            if (
                _actor_matches(edited_by, effective_user)
                and edited_date
                and edited_date != created_date
                and edited_date != closed_date
            ):
                _emit(
                    bug_id=bug_id,
                    iso_date=edited_date,
                    action="edited",
                    actor=edited_by,
                    project_name=proj_name,
                    product_name=product_name,
                    module_name=module_name,
                    title=title,
                    status=status,
                )
        else:
            # 未指定人员且含多人的导出表：默认收录全部创建与关闭事件
            _emit(
                bug_id=bug_id,
                iso_date=created_date,
                action="created",
                actor=created_by,
                project_name=proj_name,
                product_name=product_name,
                module_name=module_name,
                title=title,
                status=status,
            )
            if closed_date:
                _emit(
                    bug_id=bug_id,
                    iso_date=closed_date,
                    action="closed",
                    actor=closed_by,
                    project_name=proj_name,
                    product_name=product_name,
                    module_name=module_name,
                    title=title,
                    status=status,
                )

    events.sort(key=lambda e: (e.event_date, 0 if e.action == "created" else (1 if e.action == "closed" else 2), e.bug_id))
    by_date: dict[str, list[ZentaoBugEvent]] = defaultdict(list)
    for ev in events:
        by_date[ev.event_date].append(ev)

    label = source_path.name if source_path.is_file() else f"{source_path.name}/ ({loaded_files}个文件)"
    return ZentaoCollectionResult(
        source_label=label,
        files_loaded=loaded_files,
        total_rows=len(all_rows),
        matched_user=effective_user,
        events=events,
        events_by_date=dict(by_date),
        warning="；".join(warnings),
    )


def format_zentao_events_for_prompt(
    events: list[ZentaoBugEvent],
    *,
    max_titles_per_module: int = 3,
    max_modules: int = 6,
) -> list[str]:
    """将单日禅道事件按「动作 + 所属模块」聚合成高信噪比摘要行（避免 15 条 Bug 刷屏）。"""
    if not events:
        return []

    action_label = {
        "created": "提报Bug",
        "closed": "回归验证并关闭Bug",
        "edited": "复测/更新跟进Bug",
    }
    grouped: dict[tuple[str, str], list[ZentaoBugEvent]] = {}
    for ev in events:
        mod = ev.module_name or ev.product_name or ev.project_name or "通用模块"
        grouped.setdefault((ev.action, mod), []).append(ev)

    # 按该分组数量降序，优先呈现当天测试最密集的模块
    sorted_groups = sorted(grouped.items(), key=lambda kv: (-len(kv[1]), kv[0][0], kv[0][1]))
    lines: list[str] = []
    for (act, mod), items in sorted_groups[:max_modules]:
        sample_titles: list[str] = []
        for it in items:
            t = it.title[:48] + ("…" if len(it.title) > 48 else "")
            if t and t not in sample_titles:
                sample_titles.append(t)
            if len(sample_titles) >= max_titles_per_module:
                break
        titles_str = "；".join(sample_titles)
        more = f" 等共{len(items)}条" if len(items) > len(sample_titles) else f"（{len(items)}条）"
        lines.append(f"[{action_label.get(act, act)}] 【{mod}】{titles_str}{more}")

    if len(sorted_groups) > max_modules:
        rest_cnt = sum(len(v) for _, v in sorted_groups[max_modules:])
        lines.append(f"...（其余 {len(sorted_groups) - max_modules} 个模块共 {rest_cnt} 条已省略）")
    return lines
