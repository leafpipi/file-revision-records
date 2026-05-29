# file-revision-records

用于生成质量体系文件升版记录的 Codex skill。

当公司质量手册、程序文件、管理文件等受控文件发生更改升版时，本 skill 可以根据“旧版文件路径 + 新版文件路径 + 发放部门 + 输出目录”，自动生成或更新相关记录。

## 主要功能

- 读取前后两版 Word 文件，识别文件名称、文件编号、版本号。
- 从新版文件的“文件更改记录”最后一条读取实施日期，作为记录日期。
- 比较前后版本正文差异，生成《文件评审/更改申请单》中的“评审/更改后内容”。
- 自动使用 `4-记录\程序文件记录` 中同名记录模板。
- 如果同名模板有多个版本，自动选择最高版本模板。
- 保留原模板格式，包括文件头、表格、签字框、页眉页脚等。
- 自动生成发放、作废、销毁相关记录。

## 生成的记录

通常会生成以下文件：

- `JL-CX01-01 文件评审更改申请单`
- `JL-CX01-03 文件发放回收登记表`
- `JL-CX01-05 文件销毁记录`
- `JL-CX01-06 文件作废保留清单`
- `revision-summary.md`

## 发放部门规则

发放部门需要每次生成时指定，支持部门编号或部门名称。

部门编号：

| 编号 | 部门 |
|---|---|
| 01 | 总经理 |
| 02 | 管理者代表 |
| 03 | 质量部 |
| 04 | 研发部 |
| 05 | 综合管理部 |
| 06 | 市场部 |
| 07 | 生产部 |

注意：

- `02 管理者代表` 和 `03 质量部` 为必填部门。
- 生产部目前已取消，通常不要使用 `07`。
- 《文件发放回收登记表》中，同一个文件只占一行；多个发放编号和部门在同一单元格内分行显示。
- 文件作废时，所有发放部门都作废。
- 文件销毁时，`03 质量部` 的旧版不销毁，作为作废留档；其他发放部门的旧版进入销毁记录。

## 日期规则

记录日期默认从新版文件的“文件更改记录”最后一条记录中读取“实施日期/实施时间”。

如果无法自动读取实施日期，脚本会停止并提示，需要手工确认日期或使用 `--issue-date` 指定。

## 使用方式

在 Codex 中可以直接这样调用：

```text
用 file-revision-records skill 生成升版记录。
旧版：F:\GitCode\xingjian_files\codex\2 程序文件\旧版文件.doc
新版：F:\GitCode\xingjian_files\codex\2 程序文件\新版文件.doc
发放部门：01,02,03,05,06
输出目录：F:\GitCode\xingjian_files\codex\记录测试
更改原因：更新参考法规
```

也可以直接运行脚本：

```powershell
python scripts\generate_revision_records.py `
  --old "F:\GitCode\xingjian_files\codex\2 程序文件\旧版文件.doc" `
  --new "F:\GitCode\xingjian_files\codex\2 程序文件\新版文件.doc" `
  --departments "01,02,03,05,06" `
  --output "F:\GitCode\xingjian_files\codex\记录测试" `
  --change-reason "更新参考法规"
```

## 常用参数

| 参数 | 说明 |
|---|---|
| `--old` | 旧版文件路径 |
| `--new` | 新版文件路径 |
| `--departments` | 发放部门，必填，可用编号或部门名 |
| `--output` | 生成记录保存目录 |
| `--change-reason` | 更改原因 |
| `--issue-date` | 手工指定实施日期；通常不需要，默认从新版文件读取 |
| `--templates-root` | 记录模板目录；默认使用公司 `4-记录\程序文件记录` |

## 文件说明

| 文件 | 作用 |
|---|---|
| `SKILL.md` | Codex skill 的触发说明和使用规则 |
| `scripts/generate_revision_records.py` | 生成升版记录的核心脚本 |
| `references/company_file_control.md` | 公司文件控制规则摘要 |
| `agents/openai.yaml` | skill 在 Codex 界面中的元数据 |
| `调用时的输入模板.txt` | 日常调用时可复制的提示词模板 |

## 适用环境

- Windows
- 已安装 Microsoft Word
- Python 环境中可使用 `python-docx`
- 需要能访问公司文件目录和记录模板目录

对于 `.doc` 文件，脚本会调用本机 Word COM 读取和填写模板，因此建议在本机 Codex 环境中运行。
