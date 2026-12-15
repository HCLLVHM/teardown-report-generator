# 参与贡献

感谢你关注拆机报告生成器！欢迎通过 Issue 和 Pull Request 改进这个项目。

## 先读这些

- [README.md](README.md) / [README.en.md](README.en.md)：功能、安装与使用方式。
- [使用说明.md](使用说明.md)：字段映射、目录结构与命令行参数。
- [SECURITY.md](SECURITY.md)：安全问题请私下报告，不要公开披露。
- [行为准则](#行为准则)：保持友善、尊重与耐心。

## 隐私第一

本仓库及 Release 中的所有照片、序列号、记录表、报告和截图均使用程序合成的演示数据。**任何提交都不得包含真实照片、真实序列号、客户或公司名称、人员姓名、内部编号、本地路径或未经授权的模板素材。**

提交前请检查：

- 不要提交 `config.user.json`、生成的 `.pptx`、日志或临时目录（见 `.gitignore`）。
- 新增截图或示例时优先使用 `examples/demo-photos` 或程序合成数据。
- 如不确定是否敏感，请先脱敏或只描述问题。

## 开发环境

需要 Windows + Python 3.9+（含 Tkinter）。

```bash
git clone https://github.com/HCLLVHM/teardown-report-generator.git
cd teardown-report-generator
python -m venv .venv
.venv\Scripts\activate
python -m pip install -r requirements.txt -r requirements-dev.txt
```

## 运行测试

```bash
python tests/smoke_core.py
python tests/test_meta_edge.py
python tests/test_per_sn_names.py
python tests/check_i18n.py
python tests/e2e_build.py
python tests/test_heic.py
```

CLI 冒烟测试：

```bash
python 拆机报告生成器.py --cli -i examples/demo-photos -x examples/demo-record.xlsx -t 背景.pptx -o tests/ci-output.pptx
```

Windows CI 会在 Python 3.11 与 3.12 上自动执行这些检查。若新增功能，请同时补充测试或说明，并在 PR 中写明验证方式。

## 代码与文档约定

- 保持完全离线运行；不要加入联网上报、遥测或自动下载逻辑。
- 用户可见文案尽量同步更新中文与英文（必要时更新越南语）；修改帮助、手册或截图时运行对应工具脚本。
- 保留现有公开 CLI 参数与配置文件兼容性；如必须调整，请在 CHANGELOG 中说明。
- 提交信息建议使用 `feat: / fix: / docs: / test: / chore:` 等前缀。
- 不要提交构建产物（`dist/`、`build/`）、缓存（`__pycache__/`）或用户配置。
- 修改 README 或文档时，请确保相对链接与示例文件一致。

## 提交 Pull Request

1. 从 `main` 创建分支，保持改动聚焦。
2. 确认不包含真实数据与敏感信息。
3. 运行相关测试，并在 PR 模板中填写验证结果。
4. 在 `CHANGELOG.md` 的 `[Unreleased]` 下补充重要变更（纯文档或小修复可免）。

## 发布与打包说明

- 公开 Release 由维护者统一发布；不要在未沟通的情况下向 Release 上传本地构建的压缩包。
- `.github/workflows/release.yml` 仅支持维护者手动触发（`workflow_dispatch`），用于在 GitHub Actions 中重新打包并校验资产；普通 CI 不会生成或发布可执行文件。
- 发布前请运行完整测试，并确认安装包/文档/示例均已脱敏。

## 行为准则

参与本项目即表示你同意：尊重不同背景与经验的参与者；禁止骚扰、歧视、人身攻击与发布他人隐私信息；对事不对人，帮助他人理解问题。维护者有权删除不当内容或限制违规账号参与。

## 问题与讨论

- 使用问题、想法交流：GitHub Discussions。
- 可复现的 Bug、功能请求：按 Issue 模板提交。
- 安全漏洞：见 [SECURITY.md](SECURITY.md)。
