# 更新日志

本文件记录拆机报告生成器的重要变更。格式参考 [Keep a Changelog](https://keepachangelog.com/zh-CN/1.1.0/)，版本号遵循 [语义化版本](https://semver.org/lang/zh-CN/)。

## [Unreleased]

### Added

- GitHub Pages 项目主页（[在线访问](https://www.labdrop.top/teardown-report-generator/)）。
- GitHub Actions：Windows 回归测试 CI、CodeQL 代码扫描，以及仅由维护者手动触发的 Release 打包工作流。
- 社区协作文件：Issue 模板、PR 模板、[CONTRIBUTING.md](CONTRIBUTING.md)、[SECURITY.md](SECURITY.md)、[THIRD_PARTY_LICENSES.md](THIRD_PARTY_LICENSES.md)、Dependabot 配置。
- 仓库新增 1280×640 Social Preview 预览图。

### Changed

- 中英文 README 增加最新版本下载入口、CI/发布/下载徽章、目录与适用场景说明。

## [1.4.0] - 2026-12-19

### Added

- 新增生成前预检与数据体检（`core/health.py`）：汇总坏图、HEIC 解码、重复 SN、SN 冲突、记录表、模板与输出等问题，并输出可读问题清单。
- 新增 PPT 模板校验与报告样式配置（`core/template.py`）：支持封面标题与副标题、页眉页脚、Logo、字体、配色、每页网格等样式，配置保存到 `config.user.json`。

### Changed

- 更新报告渲染与配置逻辑，补充 V1.4 核心与界面测试。
- Windows 发布包更新为 `teardown-report-generator-v1.4.0.zip`（R2 直链与 GitHub Releases 均提供）。

## [1.3.0] - 2026-12-15

### Added

- 首次开源发布：脱敏后的源码、合成演示照片、演示记录表、示例报告、使用手册与界面/报告预览图。
- 面向 Windows 10/11 x64 的单文件程序安装包，可通过 [Releases](https://github.com/HCLLVHM/teardown-report-generator/releases/tag/v1.3.0) 下载。
- 自动扫描照片目录并生成拆机报告 PPTX（界面与命令行两种使用方式）。
- 中 / English / Tiếng Việt 界面与报告语言。
- HEIC/HEIF 照片支持、固定网格与自动分页排版、合并或每个 SN 单独导出。
- 匹配 Excel 记录表（SN_List / Teardown_Record / BOM）与可配置报告编号规则。

[Unreleased]: https://github.com/HCLLVHM/teardown-report-generator/compare/v1.4.0...HEAD
[1.4.0]: https://assets.labdrop.top/apps/teardown-report-generator/releases/1.4.0/teardown-report-generator-v1.4.0.zip
[1.3.0]: https://github.com/HCLLVHM/teardown-report-generator/releases/tag/v1.3.0
