<div align="center">
  <h1>Excel2SogouTxT</h1>
  <p>把 Excel 单列词汇批量转换成搜狗输入法可导入 TXT 词库的桌面小工具</p>
  <img alt="Python" src="https://img.shields.io/badge/Python-3.x-3776AB?logo=python&logoColor=white"> <img alt="Tkinter" src="https://img.shields.io/badge/GUI-Tkinter-4B8BBE"> <img alt="Output" src="https://img.shields.io/badge/Output-GBK%20TXT-orange">
</div>

<p align="center">
🇨🇳 <a href="./README.md">简体中文</a> | 🇺🇸 <a href="./README.en.md">English</a>
</p>

## 目录

- [简介](#简介)
- [特性](#特性)
- [环境要求](#环境要求)
- [安装](#安装)
- [快速开始](#快速开始)
- [使用说明](#使用说明)
- [配置](#配置)
- [项目结构](#项目结构)
- [常见问题](#常见问题)
- [贡献](#贡献)
- [许可证](#许可证)

## 简介

一个基于 Python + Tkinter 的 Excel 批量转换工具：读取 `.xlsx` 中指定列的全部单元格，按行输出为搜狗输入法词库格式的 TXT。

适用于人名词库、公司名称、地名、专业术语、自定义词库、大规模名单导入等场景。

## 特性

| 特性 | 说明 |
|---|---|
| 单列批量读取 | 指定任意 Excel 列，逐行读取 |
| 列名自适应 | 支持 `A`、`B`、`AA` 等字母列，内部换算为列号 |
| 大规模处理 | `openpyxl` 只读模式（`read_only=True`），流式遍历，不整表载入内存 |
| 后台线程 | 转换在工作线程执行，主界面通过 `queue` 每 100ms 刷新 |
| 空白过滤 | 跳过 `None` 与仅含空白的单元格 |
| 可选去重 | 使用 `set` 记录已出现的词，默认开启 |
| 两种输出模式 | 纯词汇 / 带拼音（可同时生成简拼） |
| GBK 输出 | 以 `gbk` 编码写入，`errors="replace"` 容错 |
| 打包分发 | `构建.bat` 用 PyInstaller `--onefile -w` 生成单文件 EXE |

## 环境要求

- Python 3.x
- 第三方库：`openpyxl`（读取 xlsx）、`pypinyin`（拼音模式）
- 打包另需 `pyinstaller`

> [!NOTE]
> 仓库未提供 `requirements.txt`，依赖按 `main.py` 的 import 得出。

## 安装

```bash
pip install openpyxl pypinyin
```

或直接运行仓库中已打包的 `main.exe`（Windows，无需 Python 环境）。

## 快速开始

```bash
python main.py
```

界面步骤：

1. 点击「选择文件」，选中 `.xlsx`。
2. 在「数据所在列」填列字母（默认 `A`）。
3. 选择「转换模式」：纯词汇 / 带拼音。
4. 按需勾选「自动去除重复词汇」「拼音版同时生成简拼」。
5. 点击「开始转换」，在弹出的保存对话框确认输出路径。

默认输出文件名：`<Excel 文件名>_搜狗词库.txt`。

## 使用说明

### 输出格式

**模式 1：纯词汇**

```text
张三
李四
某某科技有限公司
```

**模式 2：带拼音**（完整拼音 + 可选简拼）

```text
'zhang'san 张三
'zs 张三
```

完整拼音由 `pypinyin.lazy_pinyin(word)` 逐字生成后以 `'` 连接，**行首也带一个 `'`**；简拼取每段拼音首字母，同样以 `'` 连接并带行首 `'`。

> [!NOTE]
> 拼音模式下，同一个词会输出两行（完整拼音一行 + 简拼一行）。去重基于原始词汇，因此两行不会被拆开去重。

### 编码说明

输出固定使用 `gbk` 编码（Windows 中文环境 ANSI），写入时 `errors="replace"`。生僻字或 emoji 会被替换，不会中断转换。

> [!WARNING]
> 用 UTF-8 编辑器打开输出文件会显示乱码，这是预期行为。请用 Windows 记事本或支持 GBK 的编辑器查看。

### 打包

```bat
构建.bat
```

脚本执行 `pyinstaller --onefile -w main.py`，把 `dist\main.exe` 移到仓库根目录并清理 `build/`、`dist/`、`*.spec`。

## 配置

本项目无配置文件。可调项均在界面上：

| 界面项 | 取值 | 默认 | 说明 |
|---|---|---|---|
| 数据所在列 | Excel 列字母 | `A` | 大小写不敏感，内部按 26 进制换算 |
| 转换模式 | 1 = 纯词汇；2 = 带拼音 | `1` | 单选按钮 |
| 自动去除重复词汇 | 勾选 | 开启 | 按原始词汇去重 |
| 拼音版同时生成简拼 | 勾选 | 开启 | 仅模式 2 生效 |

## 项目结构

```text
.
├── main.py        # 全部逻辑：GUI + 列换算 + 后台转换线程
├── main.exe       # PyInstaller 打包产物（Windows）
├── 构建.bat       # 打包脚本
└── README.md
```

`main.py` 主要成员：

| 成员 | 说明 |
|---|---|
| `ExcelToSogouApp` | Tkinter 主窗口类 |
| `ExcelToSogouApp.column_to_number(column)` | 静态方法，列字母 → 列号 |
| `ExcelToSogouApp.select_file()` | 选择 Excel |
| `ExcelToSogouApp.start_convert()` | 校验参数、选择输出路径、启动线程 |
| `ExcelToSogouApp.convert_worker(...)` | 后台读取与写出 |
| `ExcelToSogouApp.process_queue()` | 主线程消费消息队列 |
| `main()` | 创建 `tk.Tk()` 并进入主循环 |

## 常见问题

- **点击「开始转换」没反应**：确认已选文件且列字母合法（只能包含 A–Z）。
- **输出乱码**：文件是 GBK 编码，用 UTF-8 打开必然乱码，换编辑器即可。
- **只有部分词汇**：检查是否命中了去重；或数据不在所选列。
- **内存占用高**：`read_only=True` 已尽量避免整表载入；若 Excel 本身含大量样式，关闭其他程序后再试。
- **生僻字变成 `?`**：GBK 无法表示该字符，`errors="replace"` 导致。需要完整 Unicode 时自行改编码为 `utf-8`。

## 贡献

- 保持单文件结构，`main.py` 内按区块注释组织。
- 修改输出格式前先确认搜狗词库的实际导入要求。
- 提交前手动跑一次模式 1 / 模式 2 各一遍。

## 许可证

未声明 License。
