# Agent Skills

可复用 AI Agent Skills 合集。

## 已发布 Skills

| Skill | 用途 | 入口 |
|:---|:---|:---|
| `test-report-generator` | 生成或增量改版问题分析报告、全过程测试报告、技术简介、操作手册、测试大纲等可编辑 Word 文档；默认使用公司 V1.6 母版，含公司封面、页眉 Logo、水印、自动目录、修改历史、三线表与页码，也可切换极简布局或用户授权提供的兼容模板 | [`skills/test-report-generator/SKILL.md`](skills/test-report-generator/SKILL.md) |
| `ppt-report-generator` | 生成可编辑技术汇报、培训、项目介绍、数据汇报和科普 PPT；内置白底深蓝、细边框、四色阶段编码、原生流程图与表格的视觉基线 | [`skills/ppt-report-generator/SKILL.md`](skills/ppt-report-generator/SKILL.md) |

## 仓库结构

- `skills/<skill-name>/SKILL.md`：Skill 入口说明
- `skills/<skill-name>/scripts/`：可复用脚本（可选）
- `skills/<skill-name>/references/`：参考资料（可选）
- `skills/<skill-name>/examples/`：合成示例（可选）

## 使用方式

### 一键安装（推荐）

新电脑或已安装旧版，都可以直接使用 `skills` CLI 安装或覆盖更新到用户级技能目录：

```powershell
npx --yes skills add AUMIN0715/agent-skills --skill test-report-generator --global --copy --yes
```

检测到已安装版本时会提示覆盖并更新为最新版。仅安装到当前项目时，把 `--global` 换成 `--project`，技能会安装到项目的 `.agents/skills/test-report-generator/`。安装后重启 Agent 或新开会话即可使用。

### 手动安装

1. 将目标 Skill 目录复制到你的 Agent 技能目录（常见为 `.agents/skills/` 或 `.codex/skills/`，具体以所用 Agent 为准）。
2. 按该 Skill 的 `SKILL.md` 与示例运行。`test-report-generator` 的 Python 脚本依赖 `python-docx`；使用 Word 自动刷新目录需要 Windows 上的 Microsoft Word。

### 更新已下载的旧版

本仓库不会自动覆盖已经复制到本机或 Agent 技能目录中的副本。旧版使用中性模板 `assets/报告模板.docx`，新版已改用公司 V1.6 母版 `assets/公司模板_V1.6.docx`。

更新时请删除旧的 `test-report-generator` 整个目录，再从本仓库重新下载同名目录放到原技能目录；如果使用 Git 克隆，在仓库根目录执行 `git pull` 后，将最新的 `skills/test-report-generator` 重新复制到技能目录。不要只替换单个脚本，以免留下旧模板。

`ppt-report-generator` 也使用同一套更新方式：删除旧的同名目录后重新安装，或 `git pull` 后复制最新目录。

### test-report-generator 快速上手

内置 `assets/公司模板_V1.6.docx` 是公司 V1.6 正式文档母版，保留公司名称、封面蓝紫橙配色、页眉 Logo、水印、修改历史与文档样式；旧报告正文和目录缓存已清空，车型、人员、日期等槽位默认使用 `XX`，生成时自动重建目录、正文、三线表与页码。在 `skills/test-report-generator/` 目录下运行：

```powershell
# 默认：使用内置公司 V1.6 模板
python scripts/generate_report.py examples/DEMO-01温控执行器问题说明报告.md --out DEMO-01_V1.0.docx

# 可选：极简无品牌布局 / 使用用户提供且授权使用的兼容模板
python scripts/generate_report.py examples/DEMO-01温控执行器问题说明报告.md --out DEMO-generic.docx --generic
python scripts/generate_report.py examples/DEMO-01温控执行器问题说明报告.md --out DEMO-custom.docx --template <template.docx>
```

生成后可用 `scripts/finalize_docx.ps1` 更新目录和页码，并导出内部预览 PDF。原始模板与旧版本文件不会被覆盖。

### ppt-report-generator 快速上手

安装：

```powershell
npx --yes skills add AUMIN0715/agent-skills --skill ppt-report-generator --global --copy --yes
```

把资料或主题交给 Agent，并说明汇报类型、页数、正式输出位置和是否需要公司 Logo。默认输出 16:9 可编辑 `.pptx`，流程、表格、卡片、时间轴和图表均为 PowerPoint 原生对象。

Skill 内包含：

- `references/visual-system.md`：色板、字号、边距和版式
- `references/deck-patterns.md`：流程 / 培训 / 项目 / 数据 / 科普页面节奏
- `references/build-workflow.md`：`python-pptx` 生成与排错
- `scripts/validate_pptx.py`：页数、空文本、占位词检查
- `scripts/render_pptx.ps1`：用 PowerPoint 导出逐页 PNG
- `assets/company-logo.png` 与 `assets/template_blank.pptx`：可选品牌资产

依赖 `python-pptx`；导出 PNG 需要 Windows 上的 Microsoft PowerPoint。

## 发布标准

- 不包含真实人名、客户信息、真实测试原始数据、内部路径或密钥；公司模板仅保留经确认可发布的通用版式。
- 每个 Skill 提供用途、依赖环境、安装方式、快速上手示例、输出说明和限制。
- 脚本和配置使用相对路径，开箱示例可以独立运行。

## 许可

代码与脚本采用 [MIT License](LICENSE)。公司名称、Logo、水印等品牌元素不包含在 MIT 授权范围内，仅限获授权人员用于公司业务文档。
