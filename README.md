# 拆机报告生成器 · Teardown Report Generator

> 把照片文件夹和记录表自动排版成拆机报告 PowerPoint 的本地桌面工具。  
> 完全本地运行：照片、记录表与生成的报告不会离开你的电脑。

[English](README.en.md) | [使用说明](使用说明.md) | [图文手册](docs/使用手册.docx) | [示例报告](examples/demo-report.pptx)

![Python](https://img.shields.io/badge/Python-3.9%2B-3776AB?logo=python&logoColor=white)
![License](https://img.shields.io/badge/License-MIT-green.svg)
![Platform](https://img.shields.io/badge/Platform-Windows-0078D6?logo=windows)

<p align="center">
  <img src="docs/shots/ui-main-zh.png" width="720" alt="拆机报告生成器主界面">
</p>

## 功能

- **批量扫描照片**：按 `型号/测试项目/SN码/照片`、`型号/SN码/照片` 或 `SN码/照片` 结构自动识别 SN；支持 jpg/jpeg/png/bmp/gif/tif/tiff/webp/heic/heif/MPO。
- **读取记录表**：可选 `.xlsx / .xlsm / .csv` 记录表（`SN_List`、`Teardown_Record`、`BOM` 工作表），表头兼容中/英/越常用别名；自动容错匹配（完全相同 → 去符号大写 → 包含），匹配不到或存在歧义时会写入日志；目录名也可作为字段回退。
- **自动生成 PPT**：封面 → SN 清单 → 每个 SN 的「SN 明细 → 拆机记录 → BOM → 照片页」；无记录数据时自动跳过拆机记录/BOM，无记录表时可用 EXIF 拍摄日期。
- **灵活排版**：自动模式按 6 / 9 / 12 / 16 等合理分页（默认每页 12 张）；手动模式支持列 × 行网格（如 4×3）；可关闭封面/清单/明细/照片文件名，可选压缩大图（默认最长边 2200px、JPEG 质量 88）。
- **多语言**：界面与报告支持中文 / English / Tiếng Việt。
- **多种输出方式**：合并为一份 PPT，或每个 SN 单独一份（自动放入同名文件夹，重名自动追加 `_2`）。
- **报告编号规则**：默认 `TR-{yyyymmdd}-{seq:03d}`，支持 `{date}`、`{yyyymmdd}`、`{yyyymm}`、`{yy}`、`{project}`、`{model}`、`{sn}`、`{customer}`、`{seq}` 等占位符，可设置起始序号。
- **命令行模式**：适合批处理或脚本集成。

## 界面与示例效果

| 主界面 | 设置与报告信息 |
| :---: | :---: |
| ![主界面](docs/shots/ui-main-zh.png) | ![设置](docs/shots/ui-settings-zh.png) |

| 封面 | SN 明细 | 照片页 |
| :---: | :---: | :---: |
| ![封面](docs/report/效果-封面.png) | ![SN 明细](docs/report/效果-SN明细.png) | ![照片页](docs/report/效果-照片页.png) |

> 仓库内 `examples/`、`docs/shots/` 和 `docs/report/` 的全部照片、记录表、报告与截图均使用程序合成的 **Demo Speaker** 演示数据，不含任何真实拆机照片、真实序列号或公司素材。演示照片中的设备为程序绘制的示意图。

## 快速开始

### 1. 安装依赖

需要 Python 3.9+，并确保 Tkinter 可用（Windows 官方 Python 安装包默认包含）。

```bash
git clone https://github.com/HCLLVHM/teardown-report-generator.git
cd teardown-report-generator
python -m pip install -r requirements.txt
```

> HEIC/HEIF 支持依赖 `pillow-heif`，已包含在 `requirements.txt` 中；若不需要处理 HEIC，可跳过安装，程序会自动回退。

### 2. 运行

```bash
python 拆机报告生成器.py
```

在界面中选择照片根目录、记录表（可选）、PPT 模板和输出路径，点击「生成报告」。也可以直接打开仓库内置示例：

- 照片根目录：`examples/demo-photos`
- 记录表：`examples/demo-record.xlsx`
- 输出：`examples/demo-report.pptx`

### 3. 命令行

```bash
python 拆机报告生成器.py --cli \
  -i examples/demo-photos \
  -x examples/demo-record.xlsx \
  -t 背景.pptx \
  -o demo-report.pptx
```

常用参数：

| 参数 | 说明 |
| --- | --- |
| `-i, --input` | 照片根目录 |
| `-o, --output` | 输出 .pptx；`--mode per-sn` 时为输出文件夹 |
| `-x, --excel` | 记录表（可选） |
| `-t, --template` | PPT 模板（默认程序目录下的 `背景.pptx`） |
| `-c, --config` | 配置文件路径 |
| `--mode single\|per-sn` | 合并一份或每个 SN 一份 |
| `--report-lang en\|zh\|vi` | 报告语言 |
| `--layout auto\|fixed` | 自动排版或固定网格 |
| `--grid 4x3` | 固定网格（列×行） |
| `--per-page N` | 每页照片数（自动模式） |
| `--customer` / `--tester` | 客户 / 测试人 |
| `--report-rule` / `--seq-start` | 报告编号规则 / 起始序号 |
| `--no-cover` 等 | 关闭对应页面或功能，完整列表见 `--help` |

## 照片目录结构

支持以下任一结构（可混合）：

```text
照片根目录/
├── 型号A/
│   ├── 测试项目1/
│   │   └── SN0001/
│   │       ├── IMG_0001.jpg
│   │       └── IMG_0002.jpg
│   └── SN0002/
│       └── IMG_0003.jpg
└── SN0003/
    └── IMG_0004.jpg
```

建议目录名使用真实 SN，便于与记录表 `SN_List` 匹配。记录表字段映射、模板制作及更多细节请见 [使用说明](使用说明.md) 与 [图文手册](docs/使用手册.docx)。

## 示例报告

- [示例 PPT](examples/demo-report.pptx)：由 3 个 SN、24 张合成照片与演示记录表自动生成（10 页）。
- [演示记录表](examples/demo-record.xlsx)：`SN_List / Teardown_Record / BOM` 三个工作表。
- `examples/demo-photos/`：演示照片（程序合成的示意图）。
- `docs/report/`：报告页面效果预览。
- `docs/shots/`：界面与记录表截图。

## 项目结构

```text
拆机报告生成器.py        # 入口：Tkinter 界面 + 命令行
core/                    # 核心逻辑：配置、记录表读取、照片处理、排版与渲染
背景.pptx                # PPT 模板
模板/拆机报告记录模板.xlsx  # 记录表模板
examples/                # 合成演示数据与示例报告
docs/                    # 截图、报告效果图、使用手册
tests/                   # 回归测试与测试素材
tools/                   # 开发/构建工具（生成演示素材、手册、图标等）
使用说明.md              # 文字版使用说明
拆机报告生成器.spec       # PyInstaller 打包配置（可选，自行打包用）
```

## 打包为单文件程序

仓库提供 PyInstaller 配置，可自行打包：

```bash
pip install -r requirements-dev.txt
pyinstaller 拆机报告生成器.spec
```

打包产物输出到 `dist/`。本仓库不强制要求发布可执行文件；从源码运行即可使用全部功能。

## 隐私与数据安全

- 工具完全离线运行，不会上传照片、记录表或生成报告。
- 仓库内所有示例图片均为程序合成的示意图；示例记录表、报告使用虚构的 `Demo Speaker` / `Demo Customer` / `Demo Tester` 数据。
- 截图与示例报告由脚本重新生成并已去除真实路径、序列号、人员与公司信息。
- `config.user.json`、个人配置与生成文件已通过 `.gitignore` 排除，提交前请自行确认不要带入真实数据。

## 开发与测试

```bash
pip install -r requirements.txt -r requirements-dev.txt
python tests/smoke_core.py
python tests/e2e_build.py
python tests/test_meta_edge.py
python tests/test_per_sn_names.py
python tests/test_heic.py
python tests/check_i18n.py
```

部分测试涉及 GUI 截图、Word 手册生成或 Windows 自动化（`win32com`），仅在 Windows 上运行；完整说明见 [使用说明](使用说明.md)。

## 许可

本项目基于 [MIT License](LICENSE) 开源。模板与依赖库遵循各自的许可协议。
