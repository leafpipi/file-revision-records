#!/usr/bin/env python3
"""Generate controlled document revision records from old/new file versions."""

from __future__ import annotations

import argparse
import datetime as dt
import difflib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree as ET

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt


DEFAULT_TEMPLATES_ROOT = Path(r"F:\GitCode\xingjian_files\codex\4-记录\程序文件记录")
DEFAULT_EXAMPLES_ROOT = Path(r"F:\GitCode\xingjian_files\codex\示例\文件更新")
DEFAULT_DEPARTMENTS: list[str] = []
ISSUE_NUMBERS = {
    "总经理": "01",
    "管理者代表": "02",
    "质量部": "03",
    "研发部": "04",
    "综合管理部": "05",
    "市场部": "06",
    "生产部": "07",
}
ISSUE_NAMES = {v: k for k, v in ISSUE_NUMBERS.items()}
DEPARTMENT_ALIASES = {
    "01": "总经理",
    "02": "管理者代表",
    "03": "质量部",
    "04": "研发部",
    "05": "综合管理部",
    "06": "市场部",
    "07": "生产部",
    "管代": "管理者代表",
    "管理代表": "管理者代表",
    "管理者代表": "管理者代表",
    "总经理": "总经理",
    "质量部": "质量部",
    "研发部": "研发部",
    "综合管理部": "综合管理部",
    "市场部": "市场部",
    "生产部": "生产部",
}


@dataclass
class DocInfo:
    path: Path
    text: str
    title: str
    number: str
    version: str


def norm_text(text: str) -> str:
    text = text.replace("\x07", "\n").replace("\x0b", "\n").replace("\x0c", "\n")
    text = re.sub(r"[\x00-\x08\x0e-\x1f]", "", text)
    text = re.sub(r"[ \t]+", " ", text)
    return text.strip()


def read_docx_text(path: Path) -> str:
    texts: list[str] = []
    ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
    with zipfile.ZipFile(path) as zf:
        for name in ("word/document.xml",):
            root = ET.fromstring(zf.read(name))
            for node in root.findall(".//w:t", ns):
                if node.text:
                    texts.append(node.text)
                parent = node
            for p in root.findall(".//w:p", ns):
                para = "".join(t.text or "" for t in p.findall(".//w:t", ns))
                if para:
                    texts.append(para)
    return norm_text("\n".join(texts))


def read_with_word_com(path: Path) -> str:
    script = r"""
param(
  [string]$path,
  [string]$out
)
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
  $doc = $word.Documents.Open($path, $false, $true, $false, '', '', $true, '', '', 0, $false, $false, $false, $false, $true)
  $text = $doc.Content.Text
  $doc.Close($false)
  Set-Content -LiteralPath $out -Value $text -Encoding UTF8
} finally {
  $word.Quit()
}
"""
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        ps1 = tmp_dir / "extract_word_text.ps1"
        out = tmp_dir / "doc.txt"
        ps1.write_text(script, encoding="utf-8-sig")
        cmd = [
            "powershell",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(ps1),
            "-path",
            str(path),
            "-out",
            str(out),
        ]
        subprocess.run(cmd, check=True, capture_output=True, text=True, timeout=120)
        return norm_text(out.read_text(encoding="utf-8", errors="ignore"))


def read_text(path: Path) -> str:
    suffix = path.suffix.lower()
    if suffix == ".docx":
        return read_docx_text(path)
    if suffix == ".doc":
        try:
            return read_with_word_com(path)
        except Exception as exc:
            print(f"Warning: failed to read .doc through Word COM: {exc}", file=sys.stderr)
            return ""
    if suffix in {".txt", ".md"}:
        return norm_text(path.read_text(encoding="utf-8", errors="ignore"))
    return ""


def infer_from_filename(path: Path) -> tuple[str, str, str]:
    stem = path.stem
    version = ""
    m = re.search(r"[（(]([0-9]+(?:\.[0-9]+)+)[）)]", stem)
    if m:
        version = m.group(1)
        stem = stem.replace(m.group(0), "")
    stem = re.sub(r"-\d{1,2}\.\d{1,2}$", "", stem).strip()
    m = re.match(r"([A-Za-z]+[-/][A-Za-z0-9/-]+)\s*(.+)", stem)
    if m:
        return m.group(2).strip(), m.group(1).strip(), version
    return stem.strip(), "", version


def extract_doc_info(path: Path) -> DocInfo:
    text = read_text(path)
    title, number, version = infer_from_filename(path)
    filename_version = version

    m = re.search(r"文件编号[:：]\s*([A-Za-z0-9\-/]+)", text)
    if m:
        number = m.group(1).strip()
    m = re.search(r"文件版本[:：]\s*([0-9]+(?:\.[0-9]+)+)", text)
    if m and not filename_version:
        version = m.group(1).strip()

    lines = [line.strip() for line in text.splitlines() if line.strip()]
    for line in lines[:80]:
        if 3 <= len(line) <= 40 and "程序" in line and not line.startswith(("文件编号", "文件版本")):
            title = line
            break
    if not version:
        m = re.search(r"([0-9]+(?:\.[0-9]+)+)", path.stem)
        if m:
            version = m.group(1)
    return DocInfo(path=path, text=text, title=title, number=number, version=version)


def body_lines_for_diff(text: str) -> list[str]:
    """Return document body lines, excluding change record and table of contents."""
    lines = [x.strip() for x in text.splitlines() if x.strip()]
    if not lines:
        return []

    # Prefer content after the last TOC marker; front matter often contains
    # 文件更改记录 and a duplicated 目录 block that should not appear in the
    # change application's "评审/更改后内容".
    toc_indexes = [i for i, line in enumerate(lines) if line == "目录"]
    if toc_indexes:
        lines = lines[toc_indexes[-1] + 1 :]

    # Drop TOC entries such as "1 目的 4" until the actual body starts.
    body_start = 0
    for i, line in enumerate(lines):
        if line in {"目的", "1 目的"} or re.fullmatch(r"1[.、\s]*目的", line):
            body_start = i
            break
        if i > 0 and re.fullmatch(r".{2,40}", line) and not re.search(r"\d$", line):
            next_line = lines[i + 1] if i + 1 < len(lines) else ""
            if next_line in {"目的", "1 目的"} or re.fullmatch(r"1[.、\s]*目的", next_line):
                body_start = i + 1
                break
    lines = lines[body_start:]

    ignored_prefixes = (
        "文件更改记录",
        "文件编号",
        "文件版本",
        "颁布日期",
        "编 制",
        "编制",
        "审 核",
        "审核",
        "批 准",
        "批准",
        "发放编号",
        "序号",
        "版本号",
        "修改部门",
        "主要修改内容",
        "实施日期",
        "实施时间",
        "目录",
    )
    return [line for line in lines if not line.startswith(ignored_prefixes)]


def changed_lines(old: str, new: str, limit: int = 18) -> list[str]:
    old_lines = body_lines_for_diff(old)
    new_lines = body_lines_for_diff(new)
    diff = difflib.unified_diff(old_lines, new_lines, lineterm="", n=1)
    changes: list[str] = []
    for line in diff:
        if line.startswith(("+++", "---", "@@")):
            continue
        content = line[1:].strip() if line[:1] in {"+", "-"} else line.strip()
        if not content or re.fullmatch(r"\d+(?:\.\d+)?", content):
            continue
        if content.startswith(("文件编号", "文件版本", "目录")):
            continue
        if line.startswith("+"):
            item = "新增/修改：" + content
        elif line.startswith("-"):
            item = "删除/替换：" + content
        else:
            continue
        if item in changes:
            continue
        changes.append(item)
        if len(changes) >= limit:
            break
    return changes


def extract_latest_implementation_date(text: str) -> str:
    """Find the last implementation date in the document change record area."""
    if not text:
        return ""
    section = text
    start = section.find("文件更改记录")
    if start != -1:
        section = section[start:]
    end_candidates = [idx for idx in (section.find("目录"), section.find("文件控制程序")) if idx > 0]
    if end_candidates:
        section = section[: min(end_candidates)]

    date_patterns = [
        r"(20\d{2})[./-](\d{1,2})[./-](\d{1,2})",
        r"(20\d{2})年(\d{1,2})月(\d{1,2})日",
    ]
    dates: list[str] = []
    for pattern in date_patterns:
        for m in re.finditer(pattern, section):
            year, month, day = (int(x) for x in m.groups())
            dates.append(f"{year:04d}.{month:02d}.{day:02d}")
    return dates[-1] if dates else ""


def parse_departments(value: str) -> list[str]:
    if not value.strip():
        raise ValueError("必须提供发放部门，例如 --departments \"02,03,05,06\"。")

    departments: list[str] = []
    unknown: list[str] = []
    for raw in re.split(r"[,，、;\s]+", value):
        item = raw.strip()
        if not item:
            continue
        normalized = DEPARTMENT_ALIASES.get(item)
        if not normalized:
            unknown.append(item)
            continue
        if normalized not in departments:
            departments.append(normalized)

    if unknown:
        raise ValueError(f"无法识别的发放部门：{', '.join(unknown)}。请使用编号 01-07 或标准部门名称。")

    codes = {ISSUE_NUMBERS[d] for d in departments}
    missing = []
    if "02" not in codes:
        missing.append("02 管理者代表")
    if "03" not in codes:
        missing.append("03 质量部")
    if missing:
        raise ValueError("文件发放部门必须包含：" + "、".join(missing) + "。请补充后重新生成。")
    return departments


def version_change_type(old_v: str, new_v: str) -> str:
    def parts(v: str) -> tuple[int, int] | None:
        m = re.match(r"^(\d+)\.(\d+)$", v or "")
        return (int(m.group(1)), int(m.group(2))) if m else None

    old_p, new_p = parts(old_v), parts(new_v)
    if not old_p or not new_p:
        return "无法自动判断版本升版类型，请人工确认。"
    if new_p[0] > old_p[0]:
        return "主版本升版：文件有重大增加、删节或意思表述重大变化。"
    if new_p[0] == old_p[0] and new_p[1] > old_p[1]:
        return "修订状态升版：文件内容未发生重大含义变化。"
    return "版本号未按常规递增，请人工确认。"


def template_version(path: Path) -> tuple[int, ...]:
    """Return comparable version tuple from Chinese parentheses, base template is 0."""
    m = re.search(r"[（(]([0-9]+(?:\.[0-9]+)*)[）)]", path.stem)
    if not m:
        return (0,)
    return tuple(int(x) for x in m.group(1).split("."))


def find_template(root: Path, record_code: str, record_name: str) -> Path:
    candidates = list(root.glob(f"{record_code}*{record_name}*.doc*"))
    if not candidates:
        raise FileNotFoundError(f"Template not found for {record_code} {record_name} under {root}")
    return sorted(candidates, key=lambda p: (template_version(p), p.stat().st_mtime), reverse=True)[0]


def doc_output_path(out_dir: Path, template: Path, file_stem: str) -> Path:
    return out_dir / f"{template.stem}--{file_stem}{template.suffix}"


def write_json(path: Path, data: dict) -> None:
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def fill_records_with_word_com(payload: dict, out_dir: Path) -> None:
    """Fill copied Word templates in-place while preserving template layout."""
    script = r"""
param(
  [string]$jsonPath
)
$ErrorActionPreference = 'Stop'
$payload = Get-Content -LiteralPath $jsonPath -Encoding UTF8 -Raw | ConvertFrom-Json
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0

function Set-CellText($table, [int]$row, [int]$col, [string]$text) {
  try {
    $cell = $table.Cell($row, $col)
    $range = $cell.Range
    $range.End = $range.End - 1
    $range.Text = $text
  } catch {
    Write-Warning "Could not set cell $row,$col : $($_.Exception.Message)"
  }
}

function Enable-AutoRowFit($table) {
  try {
    # wdRowHeightAuto = 0. This keeps the template layout but lets rows grow
    # when multiline departments or long change descriptions need more space.
    $table.Rows.HeightRule = 0
    $table.Rows.Height = 0
    $table.AllowAutoFit = $true
    foreach ($row in $table.Rows) {
      $row.HeightRule = 0
      $row.Height = 0
    }
  } catch {
    Write-Warning "Could not enable automatic row fit: $($_.Exception.Message)"
  }
}

try {
  foreach ($rec in $payload.records) {
    Copy-Item -LiteralPath $rec.template -Destination $rec.output -Force
    $doc = $word.Documents.Open($rec.output, $false, $false)
    $table = $doc.Tables.Item(1)

    if ($rec.kind -eq 'change') {
      Set-CellText $table 1 2 $payload.new.title
      Set-CellText $table 2 2 $payload.new.number
      Set-CellText $table 2 4 $payload.old.version
      Set-CellText $table 3 2 '□初次发布 ☑更改'
      Set-CellText $table 3 4 $payload.new.version
      Set-CellText $table 4 1 ("评审/更改位置及原因：`r`n      " + $payload.reason)
      $content = "评审/更改后内容：`r`n" + (($payload.changes -join "`r`n")) + "`r`n`r`n                                             申请人：          日期："
      Set-CellText $table 5 1 $content
    }

    if ($rec.kind -eq 'issue') {
      $issueNos = ($payload.departments | ForEach-Object { $_.issue_no }) -join "`r`n"
      $depNames = ($payload.departments | ForEach-Object { $_.name }) -join "`r`n"
      Set-CellText $table 2 1 $issueNos
      Set-CellText $table 2 2 $payload.new.number
      Set-CellText $table 2 3 $payload.new.title
      Set-CellText $table 2 4 $depNames
      Set-CellText $table 2 5 $payload.issue_date
    }

    if ($rec.kind -eq 'destroy') {
      Set-CellText $table 2 1 $payload.old.number
      Set-CellText $table 2 2 $payload.old.title
      Set-CellText $table 2 3 $payload.old.version
      Set-CellText $table 2 4 $payload.destroy_count
      Set-CellText $table 16 2 $payload.reason
    }

    if ($rec.kind -eq 'obsolete') {
      Set-CellText $table 2 1 '1'
      Set-CellText $table 2 2 $payload.old.title
      Set-CellText $table 2 3 $payload.old.number
      Set-CellText $table 2 4 $payload.old.version
      Set-CellText $table 2 5 ($payload.issue_date + '作废，' + $payload.department_count + '份')
    }

    Enable-AutoRowFit $table
    $doc.Save()
    $doc.Close($false)
  }
} finally {
  $word.Quit()
}
"""
    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        ps1 = tmp_dir / "fill_revision_records.ps1"
        payload_path = tmp_dir / "payload.json"
        ps1.write_text(script, encoding="utf-8-sig")
        write_json(payload_path, payload)
        cmd = [
            "powershell",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(ps1),
            "-jsonPath",
            str(payload_path),
        ]
        subprocess.run(cmd, check=True, capture_output=True, text=True, timeout=180)


def build_template_records(
    out_dir: Path,
    templates_root: Path,
    old: DocInfo,
    new: DocInfo,
    issue_date: str,
    reason: str,
    changes: list[str],
    departments: list[str],
    file_stem: str,
) -> dict[str, Path]:
    change_template = find_template(templates_root, "JL-CX01-01", "文件评审更改申请单")
    issue_template = find_template(templates_root, "JL-CX01-03", "文件发放回收登记表")
    destroy_template = find_template(templates_root, "JL-CX01-05", "文件销毁记录")
    obsolete_template = find_template(templates_root, "JL-CX01-06", "文件作废保留清单")

    outputs = {
        "change_application": doc_output_path(out_dir, change_template, file_stem),
        "issue_recall": doc_output_path(out_dir, issue_template, file_stem),
        "destruction": doc_output_path(out_dir, destroy_template, file_stem),
        "obsolete_retention": doc_output_path(out_dir, obsolete_template, file_stem),
    }
    destroy_deps = [d for d in departments if ISSUE_NUMBERS.get(d) != "03"]
    destroy_nums = ",".join(ISSUE_NUMBERS.get(d, "") for d in destroy_deps if ISSUE_NUMBERS.get(d, ""))
    destroy_count = f"{len(destroy_deps)}（{destroy_nums}）" if destroy_nums else str(len(destroy_deps))
    payload = {
        "old": {"title": old.title, "number": old.number, "version": old.version},
        "new": {"title": new.title, "number": new.number, "version": new.version},
        "reason": reason,
        "changes": changes or ["见升版文件修订内容。"],
        "issue_date": issue_date,
        "department_count": len(departments),
        "destroy_count": destroy_count,
        "departments": [{"name": d, "issue_no": ISSUE_NUMBERS.get(d, "")} for d in departments],
        "records": [
            {"kind": "change", "template": str(change_template), "output": str(outputs["change_application"])},
            {"kind": "issue", "template": str(issue_template), "output": str(outputs["issue_recall"])},
            {"kind": "destroy", "template": str(destroy_template), "output": str(outputs["destruction"])},
            {"kind": "obsolete", "template": str(obsolete_template), "output": str(outputs["obsolete_retention"])},
        ],
    }
    fill_records_with_word_com(payload, out_dir)
    return outputs


def setup_doc(title: str) -> Document:
    doc = Document()
    styles = doc.styles
    styles["Normal"].font.name = "SimSun"
    styles["Normal"].font.size = Pt(10.5)
    h = doc.add_paragraph()
    h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = h.add_run(title)
    run.bold = True
    run.font.size = Pt(16)
    return doc


def add_kv_table(doc: Document, rows: list[tuple[str, str]], widths: None = None) -> None:
    table = doc.add_table(rows=len(rows), cols=2)
    table.style = "Table Grid"
    for i, (key, value) in enumerate(rows):
        table.cell(i, 0).text = key
        table.cell(i, 1).text = value


def add_signature_lines(doc: Document, labels: list[str]) -> None:
    doc.add_paragraph("")
    for label in labels:
        doc.add_paragraph(f"{label}：                 日期：")


def write_change_application(out: Path, old: DocInfo, new: DocInfo, issue_date: str, reason: str, changes: list[str]) -> None:
    doc = setup_doc("文件评审/更改申请单")
    add_kv_table(
        doc,
        [
            ("文件名称", new.title),
            ("文件编号", new.number),
            ("变更前版本", old.version),
            ("变更后版本", new.version),
            ("评审/更改类型", "□初次发布    ☑更改"),
            ("评审/更改位置及原因", reason),
            ("评审/更改后内容", "\n".join(changes) if changes else "见升版文件修订内容。"),
        ],
    )
    doc.add_paragraph("")
    doc.add_paragraph("评审小组签名：管代、质量部、研发部、综合管理部、市场部")
    add_signature_lines(doc, ["申请人", "所在部门意见 部门经理签名", "评审组长签名"])
    doc.save(out)


def write_issue_recall(out: Path, new: DocInfo, departments: list[str], issue_date: str) -> None:
    doc = setup_doc("文件发放回收登记表")
    table = doc.add_table(rows=1, cols=9)
    table.style = "Table Grid"
    headers = ["发放编号", "文件编号", "文件名称", "部门", "发放日", "签名", "回收日", "签名", "备注"]
    for i, h in enumerate(headers):
        table.cell(0, i).text = h
    for dep in departments:
        cells = table.add_row().cells
        cells[0].text = ISSUE_NUMBERS.get(dep, "")
        cells[1].text = new.number
        cells[2].text = new.title
        cells[3].text = dep
        cells[4].text = issue_date
    doc.save(out)


def write_obsolete_retention(out: Path, old: DocInfo, departments: list[str], issue_date: str) -> None:
    doc = setup_doc("文件作废保留清单")
    table = doc.add_table(rows=2, cols=5)
    table.style = "Table Grid"
    headers = ["序号", "文件名称", "文件编号", "版本", "备注"]
    for i, h in enumerate(headers):
        table.cell(0, i).text = h
    cells = table.rows[1].cells
    cells[0].text = "1"
    cells[1].text = old.title
    cells[2].text = old.number
    cells[3].text = old.version
    cells[4].text = f"{issue_date}作废，{len(departments)}份"
    doc.save(out)


def write_destruction(out: Path, old: DocInfo, departments: list[str], issue_date: str, reason: str) -> None:
    destroy_deps = [d for d in departments if ISSUE_NUMBERS.get(d) != "03"]
    destroy_nums = ",".join(ISSUE_NUMBERS.get(d, "") for d in destroy_deps if ISSUE_NUMBERS.get(d, ""))
    doc = setup_doc("文件销毁记录")
    add_kv_table(
        doc,
        [
            ("文件编号", old.number),
            ("文件名称", old.title),
            ("文件版本", old.version),
            ("份数", f"{len(destroy_deps)}（{destroy_nums}）" if destroy_nums else str(len(destroy_deps))),
            ("销毁原因", reason or "文件升版"),
            ("销毁方式/日期", ""),
        ],
    )
    add_signature_lines(doc, ["编制人", "审核人", "批准人"])
    doc.save(out)


def write_summary(out: Path, old: DocInfo, new: DocInfo, issue_date: str, reason: str, changes: list[str], departments: list[str]) -> None:
    summary = f"""# 文件升版记录生成摘要

- 文件名称：{new.title}
- 文件编号：{new.number}
- 变更前版本：{old.version}
- 变更后版本：{new.version}
- 发放日期：{issue_date}
- 升版判断：{version_change_type(old.version, new.version)}
- 发放部门：{", ".join(departments)}
- 更改原因：{reason}

## 自动识别的主要变化

{os.linesep.join(f"- {x}" for x in changes) if changes else "- 未能自动提取正文差异，请人工补充。"}

## 后续人工事项

- 在新版文件封面加盖受控章和受控骑缝章。
- 更新受控文件清单/部门受控文件清单。
- 完成申请、评审、接收、回收、销毁相关签字和日期。
- 质量部保留一份旧版作废归档，其余旧版按批准后的销毁记录统一销毁。
"""
    out.write_text(summary, encoding="utf-8")


def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--old", required=True, help="Old version document path")
    p.add_argument("--new", required=True, help="New version document path")
    p.add_argument("--output", required=True, help="Output directory")
    p.add_argument("--templates-root", default=str(DEFAULT_TEMPLATES_ROOT))
    p.add_argument("--examples-root", default=str(DEFAULT_EXAMPLES_ROOT))
    p.add_argument("--departments", default="", help="Required. Comma-separated issue department codes or names, e.g. 02,03,05,06")
    p.add_argument("--issue-date", default="", help="Optional manual override. Default is the latest implementation date in the new file's change record.")
    p.add_argument("--change-reason", default="")
    return p.parse_args()


def main() -> int:
    args = parse_args()
    old_path = Path(args.old)
    new_path = Path(args.new)
    out_dir = Path(args.output)
    out_dir.mkdir(parents=True, exist_ok=True)

    old = extract_doc_info(old_path)
    new = extract_doc_info(new_path)
    try:
        departments = parse_departments(args.departments)
    except ValueError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2

    issue_date = args.issue_date.strip() or extract_latest_implementation_date(new.text)
    if not issue_date:
        print(
            "Error: 无法从新版文件的“文件更改记录”最后一条识别实施日期。"
            "请检查新版文件，或使用 --issue-date 手工指定已确认的实施日期。",
            file=sys.stderr,
        )
        return 2

    changes = changed_lines(old.text, new.text)
    reason = args.change_reason.strip() or "文件升版"

    stem = f"{new.number or '未编号'} {new.title} {old.version or '旧版'}-{new.version or '新版'}".strip()
    safe = re.sub(r'[\\/:*?"<>|]', "_", stem)

    templates_root = Path(args.templates_root)
    try:
        outputs = build_template_records(
            out_dir=out_dir,
            templates_root=templates_root,
            old=old,
            new=new,
            issue_date=issue_date,
            reason=reason,
            changes=changes,
            departments=departments,
            file_stem=safe,
        )
    except Exception as exc:
        print(f"Warning: template-based generation failed: {exc}", file=sys.stderr)
        print("Warning: falling back to simple generated .docx records.", file=sys.stderr)
        outputs = {
            "change_application": out_dir / f"JL-CX01-01 文件评审更改申请单--{safe}.docx",
            "issue_recall": out_dir / f"JL-CX01-03 文件发放回收登记表--{safe}.docx",
            "destruction": out_dir / f"JL-CX01-05 文件销毁记录--{safe}.docx",
            "obsolete_retention": out_dir / f"JL-CX01-06 文件作废保留清单--{safe}.docx",
        }
        write_change_application(outputs["change_application"], old, new, issue_date, reason, changes)
        write_issue_recall(outputs["issue_recall"], new, departments, issue_date)
        write_obsolete_retention(outputs["obsolete_retention"], old, departments, issue_date)
        write_destruction(outputs["destruction"], old, departments, issue_date, reason)

    outputs["summary"] = out_dir / "revision-summary.md"
    write_summary(outputs["summary"], old, new, issue_date, reason, changes, departments)

    print("Generated revision records:")
    for path in outputs.values():
        print(path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
