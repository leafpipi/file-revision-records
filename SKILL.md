---
name: file-revision-records
description: Generate or update controlled quality-system document revision records when given old and new version file paths, especially for Beijing Guanshengyun-style files using File Review/Change Application, Controlled File List, File Issue/Recall Register, Obsolete Retention List, and Destruction Record templates.
metadata:
  short-description: Generate controlled document revision records
---

# File Revision Records

Use this skill when the user provides two versions of a quality-system document and asks to prepare, generate, or update records for document change, revision, upgrade, release, recall, obsolete retention, or destruction.

## Required inputs

- Old version file path.
- New version file path.
- Receiving departments for this run, by issue number or department name. `02 管理者代表` and `03 质量部` are mandatory.
- Optional output directory. If not provided, create one next to the new file or under the current workspace.

If the user only gives one version, ask for the missing old/new path unless the task is only to draft a checklist.

## Workflow

1. Read `references/company_file_control.md` for the company-specific rules.
2. Inspect both files and identify:
   - file name/title
   - file number
   - old version and new version
   - issue/effective date if visible
   - changed sections or a concise change summary
3. Run `scripts/generate_revision_records.py` when the user wants files generated or updated. The script must copy the matching record template from `4-记录\程序文件记录` and fill that copy, not rebuild the form from scratch.
4. Review the generated records for obvious extraction issues, especially Chinese text, version numbers, file titles, and whether the original file header/signature boxes remain.
5. Tell the user which records were generated and any fields that still need manual signature/date completion.

## Script

Use the bundled script from the skill directory:

```powershell
python scripts/generate_revision_records.py --old "OLD.doc" --new "NEW.doc" --departments "02,03,05,06" --output "OUTPUT_DIR"
```

Optional arguments:

- `--templates-root`: directory containing template record files. For this company, the default candidate is `F:\GitCode\xingjian_files\codex\4-记录\程序文件记录`.
- `--examples-root`: directory containing prior filled examples. Default candidate is `F:\GitCode\xingjian_files\codex\示例\文件更新`.
- `--departments`: required comma-separated receiving department issue numbers or names, e.g. `02,03,05,06` or `管理者代表,质量部,综合管理部,市场部`. Must include `02` and `03`.
- `--issue-date`: optional manual override. By default, use the implementation date from the last row of the new file's `文件更改记录`.
- `--change-reason`: explicit reason to place in the change application and destruction record.

The script creates editable Word records and a `revision-summary.md` file. When templates are `.doc`, outputs are `.doc`; when templates are `.docx`, outputs are `.docx`. If Word COM is available on Windows, it reads and fills `.doc` and `.docx`; otherwise it falls back to simple generated `.docx` records and must warn that template format was not preserved.

If the latest implementation date cannot be read from the new file's change record, stop and ask the user to confirm the date or provide `--issue-date`. Do not silently use today's date or an example date.

## Output expectations

Generate or update these records when applicable:

- `JL-CX01-01 文件评审更改申请单`
- `JL-CX01-03 文件发放回收登记表`
- `JL-CX01-05 文件销毁记录`
- `JL-CX01-06 文件作废保留清单`

Also mention whether `受控文件清单`/`部门受控文件清单` needs updating. The script does not overwrite the master controlled file list unless the user explicitly asks and provides the target list.

For obsolete/destruction handling, all issued departments count as obsolete copies. `03 质量部` is retained and not destroyed; all other issued departments are listed for destruction.

## Template selection

For each record, find the same-name template under `4-记录\程序文件记录`. If multiple versions exist, use the highest parenthesized version number, for example `JL-CX01-01 文件评审更改申请单（0.3）.doc` is preferred over `（0.2）` and the unversioned base file.

Never discard the original template layout. Generated records should retain the template's title, file header, table geometry, signature fields, and footer/header content.

## Quality checks

- Confirm the version transition matches the company rule: minor content change increments revision state; major meaning/structure change increments main version and resets revision state to 1.
- Confirm old controlled copies are accounted for: keep one obsolete stamped archive copy, destroy the rest after approval.
- Signatures and final approval dates usually remain blank for people to complete.
