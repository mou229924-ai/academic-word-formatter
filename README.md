# Academic Word Formatter

用于给 Word 论文和实验报告排版。把 `.docx` 原稿、学校模板和排版要求交给支持 Agent Skills 的助手，它可以统一中英文字体、设置标题和缩进、把数据表改成三线表，再用桌面版 Word 刷新目录和交叉引用。你也可以单独运行仓库里的脚本，检查文档结构、比较排版前后的内容或导出 PDF。

## 用 Codex 排一份实验报告

在存放论文的项目目录打开终端，运行下面的命令安装技能。

```powershell
git clone https://github.com/mou229924-ai/academic-word-formatter.git .agents/skills/academic-word-formatter
```

也可以下载仓库 ZIP 并解压。安装后，`SKILL.md` 应位于 `.agents/skills/academic-word-formatter/SKILL.md`。把原稿和模板放进论文项目，在 Codex 中打开这个项目，新建对话。下面的请求可以直接改用你自己的文件名。

> 请用 `$academic-word-formatter` 按《学院模板.dotx》排版《实验报告.docx》。统一正文和三级标题的字体、字号及段距，把实验数据表改成三线表，保留封面布局、公式和引文。另存为《实验报告_排版.docx》，刷新目录，并导出 PDF。

没有学校模板时，可以直接写明要求，例如“正文宋体小四、英文 Times New Roman、首行缩进两个汉字”。常用字号、段落和表格的处理示例见[排版参考](references/academic-formatting-spec.md)。

## 运行环境

| 用途 | 需要的软件 |
| --- | --- |
| 检查 `.docx`、比较原稿和排版稿 | Python 3.10 或以上，两项检查都只用 Python 标准库 |
| 运行助手生成的 Python 排版脚本 | `python-docx`，可通过 `uv run --no-project --with python-docx python 排版.py` 运行 |
| 刷新目录、交叉引用或导出 PDF | Windows 桌面版 Microsoft Word 和 PowerShell，或 macOS 桌面版 Microsoft Word 和 Bash |

Git Bash 和 macOS 的统一入口也需要可用的 Python 或 `uv`。macOS 首次运行时可能需要允许终端控制 Microsoft Word。Mac 版 AppleScript 尚未在本项目中做实机验收，导出后请在 Word 中核对目录和交叉引用。

## 直接用 PowerShell

下面的命令都在**论文项目目录**执行，文件名可换成自己的。若将工具解压到了别处，把 `$scripts` 改成其中 `scripts` 文件夹的路径。平时使用 `uv` 的读者可以把命令开头的 `python` 换成 `uv run --no-project python`。

**1. 查看原稿结构。** 报告会列出标题层级、分节、表格、公式、引文域和修订记录。需要保存机器可读的报告时，可加 `--format json`。

```powershell
$scripts = ".\.agents\skills\academic-word-formatter\scripts"
python "$scripts\inspect_docx.py" ".\实验报告.docx"
```

**2. 生成排版副本。** 字体、段落和三线表由助手按要求处理，也可以运行自己写好的排版脚本。如果原稿已使用学校模板对应的样式名，只需更新样式定义，可以直接运行下面这条 Windows 命令。模板中的封面内容和页面设置需单独处理。若助手已经生成 `实验报告_排版.docx`，直接进入第 3 步。

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$scripts\word_com_ops.ps1" -Action CopyTemplateStyles -InputPath ".\实验报告.docx" -TemplatePath ".\学院模板.dotx" -OutputPath ".\实验报告_排版.docx"
```

**3. 刷新域，导出 PDF，并核对实际交付的 Word 文件。** 下面直接读取 Word 脚本返回的输出路径，即使已有同名文件也能校验本次生成的版本。

```powershell
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$result = powershell.exe -NoProfile -ExecutionPolicy Bypass -File "$scripts\word_com_ops.ps1" -Action UpdateAndExportPdf -InputPath ".\实验报告_排版.docx"
if ($LASTEXITCODE -ne 0) { $result; throw "Word 处理失败，请查看上方错误信息。" }
$delivery = ($result -join "`n") | ConvertFrom-Json
$delivery | Select-Object output_docx, output_pdf
python "$scripts\verify_docx.py" ".\实验报告.docx" $delivery.output_docx
```

只需刷新域时，第 3 步可把 `UpdateAndExportPdf` 换成 `UpdateFields`。只导出 PDF 时，可单独运行 `ExportPdf`，从 `output_pdf` 取文件路径。省略输出路径时，脚本在输入文件旁生成新文件，遇到重名会追加 `_v2`、`_v3`。显式指定 `-OutputPath` 或 `-PdfPath` 会使用给定位置，请为需要保留的旧稿另选文件名。

## Git Bash 和 macOS

在同一个论文项目目录，用 `bash` 调用统一入口。下面的校验命令以首次运行的默认文件名为例，后续运行以 `output_docx` 显示的路径为准。

```bash
tool=".agents/skills/academic-word-formatter/scripts/word_ops.sh"
bash "$tool" inspect "实验报告.docx"
# 已有排版.py 时运行，由这个脚本生成实验报告_排版.docx
bash "$tool" run-docx "排版.py"
bash "$tool" word --action UpdateAndExportPdf --input "实验报告_排版.docx"
bash "$tool" verify "实验报告.docx" "实验报告_排版_updated.docx"
```

检查报告如果显示 `strict`，可交给桌面 Word 处理，或用 `ConvertToTransitional` 生成 `.docx` 副本后再运行 `python-docx`。要在 macOS 上采用学校模板，可先在 Word 中附加模板。

## 怎么看校验结果

| 结果 | 含义与处理 |
| --- | --- |
| `PASS` | 已启用的结构和内容检查通过。交稿前再打开 PDF，查看分页、跨页表头、公式和图题的位置。 |
| `PASS_WITH_WARNINGS` | 退出码也是 `0`。阅读 `warnings`，确认每项变化符合本次排版要求。 |
| `FAIL` | 退出码为 `2`。按 `errors` 指出的表格、字段或段落，对照原稿检查。 |

Windows Word 脚本返回退出码 `3` 时，查看 JSON 中的 `field_update_errors` 和 `cleanup_errors`。引用源丢失时，在工作副本中修复对应书签或交叉引用，再刷新域。

在 Windows PowerShell 5.1 和 Word 16 上试用本版时，复制模板样式成功，联合导出两次返回 `cleanup_failed`。脚本等待 Word 退出超时，两次都回滚了本次导出。遇到这种情况，可在 Word 中打开排版副本，右键目录选择“更新域”并更新整个目录，保存 DOCX 后从“文件 → 导出”生成 PDF。用下面的命令核对刚保存的 Word 文件，最后打开 PDF 检查分页。

```powershell
python "$scripts\verify_docx.py" ".\实验报告.docx" ".\实验报告_排版.docx"
```
