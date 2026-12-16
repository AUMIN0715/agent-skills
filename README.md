# Agent Skills

个人可复用 AI Agent Skills 合集（公开脱敏版）。

## 已发布 Skills

| Skill | 用途 | 入口 |
|:---|:---|:---|
| `test-report-generator` | 生成或增量改版问题分析报告、测试大纲、技术说明等可编辑 Word 文档；内置脱敏的 V1.6 全过程测试报告版式样板，含自动目录、修改历史、三线表与页码，也可切换极简布局或用户自带兼容模板 | [`skills/test-report-generator/SKILL.md`](skills/test-report-generator/SKILL.md) |

## 仓库结构

- `skills/<skill-name>/SKILL.md`：Skill 入口说明
- `skills/<skill-name>/scripts/`：可复用脚本（可选）
- `skills/<skill-name>/references/`：参考资料（可选）
- `skills/<skill-name>/examples/`：脱敏或合成示例（可选）

## 使用方式

1. 将目标 Skill 目录复制到你的 Agent 技能目录（常见为 `.agents/skills/` 或 `.codex/skills/`，具体以所用 Agent 为准）。
2. 按该 Skill 的 `SKILL.md` 与示例运行。`test-report-generator` 的 Python 脚本依赖 `python-docx`；使用 Word 自动刷新目录需要 Windows 上的 Microsoft Word。

### test-report-generator 快速上手

内置 `assets/报告模板.docx` 是脱敏后的 V1.6 全过程测试报告版式，不含公司名、Logo、水印、人名、车型或真实测试数据。在 `skills/test-report-generator/` 目录下运行：

```powershell
# 默认：使用内置脱敏 V1.6 模板
python scripts/generate_report.py examples/DEMO-01温控执行器问题说明报告.md --out DEMO-01_V1.0.docx

# 可选：极简无品牌布局 / 使用授权且兼容的自带模板
python scripts/generate_report.py examples/DEMO-01温控执行器问题说明报告.md --out DEMO-generic.docx --generic
python scripts/generate_report.py examples/DEMO-01温控执行器问题说明报告.md --out DEMO-custom.docx --template <template.docx>
```

生成后可用 `scripts/finalize_docx.ps1` 更新目录和页码，并导出内部预览 PDF。原始模板与旧版本文件不会被覆盖。

## 发布标准

- 不包含公司内部资料、客户信息、私有模板、真实测试原始数据或密钥。
- 每个 Skill 提供用途、依赖环境、安装方式、快速上手示例、输出说明和限制。
- 脚本和配置使用相对路径，开箱示例可以独立运行。

## 许可

本项目采用 [MIT License](LICENSE)。
