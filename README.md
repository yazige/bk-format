# BK-format

把中文制度、管理办法和流程整理成可编辑的 Word 文档。适合在支持 `SKILL.md` 的助手中使用，也可以直接用 WPS 或 Word 打开模板。

[下载完整技能包](https://github.com/yazige/bk-format/releases/latest/download/BK-format.zip) · [WPS 模板](assets/BK-WPS.docx) · [Word 模板](assets/BK.dotx) · [使用说明](references/guide.md)

## 快速开始

下载并解压技能包，将整个 `bk-format` 目录放入助手的技能目录，例如 Codex 的 `~/.agents/skills/`。若已有同名私有版，请保留原目录，在独立项目中试用公开版。重新启动助手，附上 DOCX，输入：

> 请用 $bk-format 重排这份制度，保留原稿、金额和例外条款。将章、条、分项改为三级自动编号，核对内部引用。缺少审批依据的字段留空，先交付可编辑的评审稿，并说明哪些页面已实际预览。

只想检查时，输入：

> 请用 $bk-format 只检查，不修改原件。逐页指出编号、跨页表头和页码问题，列出具体位置和改法。

## 输出示例

| 原文 | 排版结果 |
| --- | --- |
| 第一章 总则 | 1. 总则 |
| 第一条 范围 | 1.1 范围 |
| （一）借阅 | 1.1.1 借阅 |
| 按第一条执行。 | 确认引用目标后改为“按第 1.1 条执行。” |

封面含审批字段和修订记录，正文从第 1 页起计。模板里的部门代码、审批和归档要求均为示例，请按所在组织的实际规则调整。公开版使用“制度文件”页眉。

## 本地运行与验证

在技能目录运行以下命令。建议使用独立的 Python 3.11 或 3.12 环境，Windows 可将 `python3` 换成 `py -3`。

```sh
python3 -m pip install -r scripts/requirements.txt
python3 -B scripts/smoke_test.py
python3 -B scripts/bk.py scan "原件.docx"
```

测试会在临时目录生成虚构的图书借阅流程，检查三级标题、条款引用、表格和原稿完整性。详见[生成计划与分页复核](references/run.md)。没有 Python 时可复制模板手工排版。

脚本遇到批注、修订、合并单元格等复杂结构时可能停止，需要在副本中保真处理。结构检查无法验证实际分页，请在目标 WPS 或 Word 中逐页预览。脚本在本地处理文件，使用 AI 助手前请确认其数据处理方式符合所在组织的要求。提交问题时请用虚构样例。

[MIT License](LICENSE)
