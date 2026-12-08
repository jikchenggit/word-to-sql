# word-to-sql

从 Word (`.docx`) 教学实验手册中一键提取 SQL / 命令行脚本的桌面工具。

## 主要功能

- **原生 Windows 桌面界面**：支持高 DPI 缩放、深色 SQL 语法高亮实时预览、统计信息展示、`Ctrl+F` 脚本内查找、大文档解析缓存、用户配置自动记忆与后台批量导出。
- **脚本结构化美化排版**：
  - 自动生成包含来源文档、教学模式与 LAB 章节目录的顶部文件头；
  - 中英文等宽对齐的 Banner 分隔块（自动适配 `-- ` / `# ` / `// ` 注释前缀）；
  - 默认跳过无命令的纯理论空章节，采用“上疏下密”的空行节奏与代码块去公共缩进；
  - 支持可选**去除终端提示符**（如 `[kingbase@node1 ~]$`、`root#`、`test=#`、`flysync>`），默认输出 Linux LF (`\n`) 换行。
- **三种教学模式切换**：
  - `完整版`：保留大标题分隔线、章节标题注释与所有命令。
  - `纯命令版`：移除所有标题与注释行，仅保留可执行命令（导出文件名自动附加 `_纯命令`）。
  - `练习填空版`：保留教学标题注释，自动将命令中的非回环 IP、密码、端口替换为 `<IP地址>` / `<密码>` / `<端口>`（导出文件名自动附加 `_练习版`）。
- **原生文件拖拽**：直接将 `.docx` 文件或文件夹拖入程序窗口即可导入并预览。
- **命令行批量模式**：支持 `python main.py --cli [-d 目录] [-o 输出目录] [-r] [--mode full|commands_only|exercise] [--keep-empty] [--strip-prompts] [--no-header] [--crlf]`。
- **一键打包与自动发版**：运行 `build_exe.bat` 可本地生成免安装单文件 `dist\WordToSQL.exe`；推送 `v*` 标签后由 GitHub Actions 自动测试并发布到 [GitHub Releases](https://github.com/jikchenggit/word-to-sql/releases)。

## 快速开始

```bash
pip install -r requirements.txt
python main.py
```
