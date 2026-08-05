[English](./README.en.md)

<!-- codex-github-rules:bilingual-summary -->
> **中文简介**：修复钉钉 Markdown 导出为 DOCX 后格式问题的工具
>
> **English summary**: A tool for fixing formatting issues after exporting DingTalk Markdown to DOCX

---
# dingtalk-md-docx-postprocess

用于处理钉钉 Markdown 导出为 DOCX 后的格式问题。  
This project post-processes formatting issues in DOCX files exported from DingTalk Markdown.

它通过 PowerShell 直接修改 DOCX 内部的 WordprocessingML XML。  
It works by directly rewriting the WordprocessingML XML inside the DOCX file with PowerShell.

## 功能 / Features

- 去掉行内代码的底纹并改为加粗。  
  Removes inline-code shading and converts it to bold text.
- 规范代码块段落缩进。  
  Normalizes code block paragraph indentation.
- 将表格内段落统一设为左对齐。  
  Forces paragraphs inside table cells to use left alignment.
- 将所有表格设为“根据窗口调整表格”。  
  Sets every table to "AutoFit to Window".
- 在处理大文档时输出阶段进度与表格进度。  
  Prints stage progress and per-table progress while processing large documents.

## 依赖 / Requirements

- 需要 Windows PowerShell 5.1 或 PowerShell 7+。  
  Requires Windows PowerShell 5.1 or PowerShell 7+.
- 输入文件应为 `.docx` 格式。  
  The input file must be a `.docx` document.
- 不依赖 Microsoft Word 安装。  
  Microsoft Word is not required.

## 用法 / Usage

处理文档并写入默认输出路径：  
Process a document and write to the default output path:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\fix-docx-inline-style.ps1 -InputPath "D:\Desktop\example.docx"
```

显式指定输出文件：  
Specify the output file explicitly:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\fix-docx-inline-style.ps1 -InputPath "D:\Desktop\example.docx" -OutputPath "D:\Desktop\example_processed.docx"
```

## 输出 / Output

脚本会打印阶段进度，避免大文档处理时看起来像卡死。  
The script prints stage progress so large-document processing does not look frozen.

处理效果示意如下：  
An example of the processed output is shown below.

<img width="2229" height="1084" alt="Image" src="https://github.com/user-attachments/assets/43443e9f-7539-4d85-a007-5802dced71b3" />

输出示例：  
Example output:

```text
Stage 1/8: Resolving input and output paths
...
Stage 5.1: Updating inline styles
Stage 5.2: Updating code block paragraphs
Stage 5.3: Updating table formatting
Table progress: 1/N
...
Completed in 12.3s
```

脚本结束时还会打印处理统计。  
It also prints processing counters at the end.

## 文件 / Files

- `fix-docx-inline-style.ps1`：主处理脚本。  
  `fix-docx-inline-style.ps1`: main processing script.
- `tests/table-autofit-test.ps1`：验证表格自适应。  
  `tests/table-autofit-test.ps1`: verifies table AutoFit behavior.
- `tests/progress-output-test.ps1`：验证阶段进度输出。  
  `tests/progress-output-test.ps1`: verifies stage progress output.
- `tests/table-progress-output-test.ps1`：验证逐表格进度输出。  
  `tests/table-progress-output-test.ps1`: verifies per-table progress output.

## 测试 / Testing

可手动执行以下回归测试：  
You can run the following regression tests manually:

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File .\tests\progress-output-test.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File .\tests\table-progress-output-test.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File .\tests\table-autofit-test.ps1
```

## 限制 / Limitations

- 脚本假设输入文档结构与钉钉导出的 DOCX 接近。  
  The script assumes the input DOCX structure is similar to DingTalk-generated exports.
- 超大文档仍可能耗时较长，但现在会输出更细的进度信息。  
  Very large documents may still take time, but the script now reports finer-grained progress.
- 发布前应检查样例文档是否包含不适合公开的内容。  
  Review sample documents before publishing to ensure they do not contain private content.

## 许可证 / License

使用 MIT 许可证。  
Released under the MIT License.
