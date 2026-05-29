# Company File Control Rules

Source: `GSY-CX-01 文件控制程序(2.2).doc` and filled examples under `示例\文件更新`.

## Responsibilities

- Quality Department controls quality-system document numbering, release, distribution, change, storage, confidentiality, recall, and destruction.
- Each functional department prepares, reviews, and applies changes for documents related to that department.
- Quality manual: Quality Department organizes preparation/revision, Management Representative reviews, General Manager approves.
- Procedure files: responsible department prepares/revises, department head or Quality Department reviews, Management Representative approves.
- Third-level files: responsible department prepares/revises, department head or Quality Department reviews, Management Representative approves.

## Change and review

Triggers for changes include:

- management review actions
- internal/external audit improvement suggestions
- corrective/preventive action suggestions
- market/customer needs or legal/regulatory changes
- organizational structure or responsibility changes
- management process changes

For all quality-system document changes, the using department fills `文件评审/更改申请单`. Approval is normally by the original approver. If another department is designated to approve, it must receive the background materials needed by the original approving department.

Review content covers conformity with standards, suitability, feasibility, operability, reasonableness, coordination with other files, completeness, and effectiveness. Review members include the Management Representative and department heads, with the Management Representative as review leader.

## Version rule

Version format is `main version.revision state`.

- No major additions/deletions and no major meaning change: increment the revision state, for example `1.1 -> 1.2`.
- Major additions/deletions or major meaning change: increment main version, for example `1.1 -> 2.1`.
- Initial version starts at `0.1`.
- After main version changes, revision state restarts from `1`, for example `1.3 -> 2.1`.

## Release and recall

After approval, the changed file follows the original file release process and the old file is declared obsolete.

Controlled files should:

- be stamped as controlled on the cover
- have controlled riding seal applied
- show issue/distribution number except technical files exempt from issue flow
- be recorded in the controlled file list

Quality Department distributes approved files in time. Receiving departments sign in `文件发放回收登记表`.

Issue numbers:

- `01` 总经理
- `02` 管理者代表
- `03` 质量部
- `04` 研发部
- `05` 综合管理部
- `06` 市场部
- `07` 生产部（已取消，do not use by default）

For each generation, use the departments provided by the user for that file. The issue list must include `02 管理者代表` and `03 质量部`; if either is missing, stop and ask the user to confirm/add it.

Example 2026 records used receiving departments:

- Quality manual: 01/02/03/04/05/06
- `部门职责、权限和岗位说明书`: 02/03/05
- `质量安全关键岗位履职管理规定`: 02/03/05

## Obsolete retention and destruction

- Quality Department recalls obsolete files replaced by the new version.
- Keep one obsolete copy stamped `作废` for archive.
- Other obsolete copies are stamped `文件销毁` on every page and destroyed.
- Fill `文件销毁记录`, submit to Management Representative for approval, and Quality Department destroys uniformly.
- Fill `文件作废保留清单` for obsolete controlled files that are retained.
- Obsolete retained files are archived long term and must not circulate on site.
- All historical technical documents involved in R&D are retained long term.

For generated records, all issued departments are obsolete/recalled. For destruction, do not destroy the `03 质量部` copy because it is retained as the obsolete archive copy; destroy the old copies issued to all other departments.

## Records to generate

- `JL-CX01-01 文件评审更改申请单`
- `JL-CX01-03 文件发放回收登记表`
- `JL-CX01-05 文件销毁记录`
- `JL-CX01-06 文件作废保留清单`

Fields typically left for manual completion:

- applicant signature/date
- department opinion
- review group signatures
- review leader signature/date
- receiver signatures
- recall signatures
- destruction preparation/review/approval signatures and dates
