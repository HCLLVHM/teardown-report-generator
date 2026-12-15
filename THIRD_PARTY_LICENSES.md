# 第三方组件许可说明

拆机报告生成器以 [MIT License](LICENSE) 开源。程序运行和可执行文件发布包中包含以下第三方组件，其版权与许可归各自项目所有。本表依据各项目公开元数据整理；如与上游发行包中的许可文本不一致，以上游项目为准。

## 随程序分发的主要组件

| 组件 | 用途 | 许可证 |
| --- | --- | --- |
| Python | 运行时 | PSF-2.0 |
| python-pptx | 生成与读取 PPTX | MIT |
| openpyxl | 读取 XLSX 记录表 | MIT |
| Pillow | 图片处理与缩放压缩 | MIT-CMU |
| pillow-heif | HEIC/HEIF 读取 | BSD-3-Clause（其预编译轮子可能包含 libheif 等原生组件，按各自项目许可分发） |
| lxml | XML 处理（python-pptx 依赖） | BSD-3-Clause |
| XlsxWriter | python-pptx 的依赖组件 | BSD-2-Clause |
| typing_extensions | 类型兼容依赖 | PSF-2.0 |
| et_xmlfile | openpyxl 的依赖组件 | MIT |
| PyInstaller | 打包工具与启动器（bootloader） | GPL-2.0-or-later，附允许分发所构建程序的特别例外 |

发布包中的 `拆机报告生成器.exe` 由 PyInstaller 打包，内含 Python 解释器及上表运行时依赖的相应文件。各组件完整许可文本请查阅其官方仓库或发行包。

## 仅开发/打包工具使用（不随程序主功能分发）

| 组件 | 用途 | 许可证 |
| --- | --- | --- |
| python-docx | 生成 Word 使用手册 | MIT |
| pywin32 | Windows 自动化脚本 | PSF |
| PyMuPDF | PDF 预览等开发脚本（可选） | AGPL-3.0（仅开发工具使用） |

## 项目内模板与示例素材

- `背景.pptx`、`模板/拆机报告记录模板.xlsx`：由本项目脚本生成的极简演示模板，随项目以 MIT 许可提供。
- `assets/` 下的图标与 Social Preview 图：由本项目脚本生成或基于项目截图制作，以 MIT 许可提供。
- `examples/`、`docs/shots/`、`docs/report/` 下的照片、演示报告与截图：均由程序生成的合成演示数据（Demo Speaker），以 MIT 许可提供；不含真实客户或公司素材。
- `docs/使用手册.docx` 与 `使用说明.md`：项目文档，以 MIT 许可提供。

如你是权利人并认为仓库内容可能涉及你的许可或隐私，请通过 Issue 联系维护者处理。
