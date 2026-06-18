# 试题分类库

试题分类库是一款面向本地试题资料整理的 Windows 桌面应用。当前里程碑聚焦于可靠导入与持久化，为后续分类和组卷能力打基础。

## 开发环境

- Python 3.12
- 默认项目目录为 `D:\BaiduSyncdisk\Codex共享\试题分类库软件`
- 默认数据根目录为 `D:\BaiduSyncdisk\Codex共享\试题分类库软件\data`
- 可通过环境变量 `QUESTION_BANK_DATA_ROOT` 覆盖数据根目录

PDF 导入只需要安装项目的 Python 依赖。DOCX 高保真转换还需要本机安装 Microsoft Word；若 Word 不可用，则需要 PATH 中存在 LibreOffice 的 `soffice` 命令作为备用。两者都不可用时，DOCX 转换会明确失败。

在项目目录中创建并激活 Python 3.12 虚拟环境后，安装开发依赖：

```powershell
python -m pip install -e ".[dev]"
```

运行全部测试：

```powershell
python -m pytest -v
```

启动桌面应用：

```powershell
question-bank
```

以上步骤可在全新 Python 3.12 环境中复现 PDF 导入路径；复现 DOCX 转换还需满足上述 Word 或 LibreOffice 先决条件。

真实 Microsoft Word 路径已在 Windows 环境完成端到端集成验证，覆盖 DOCX 转换、PDF 文本提取、题号拆分和 SQLite 持久化。LibreOffice 的同链路集成测试会在安装并可从 PATH 调用 `soffice` 的发布环境中运行。

## 当前里程碑

- 导入 PDF 和 DOCX，并按文件内容去重。
- DOCX 转换优先使用 Microsoft Word，失败时使用 LibreOffice 备用方案。
- 对带文本层、规范单栏排版的 PDF，按题号拆分试题。
- 对题卷和答案卷提供保守的文件名称配对建议。
- 通过非阻塞多文件界面执行导入，不冻结主界面。
- 失败或中断的任务可以重试。

## 尚未实现

API/AI 分类、答案题号匹配和组卷属于后续里程碑，当前版本尚未实现。请勿将现阶段的文件导入、名称建议或题号拆分能力理解为已经具备上述功能。
