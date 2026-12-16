# 技术汇报 PPT 生成 Skill

把资料整理成可编辑的技术汇报、培训或科普 PPT。默认使用白底深蓝、细边框、四色阶段编码和原生流程图的公司技术汇报风格。

## 安装

```powershell
npx --yes skills add AUMIN0715/agent-skills --skill ppt-report-generator --global --copy --yes
```

仅安装到当前项目时，把 `--global` 换成 `--project`。

## 使用

直接把资料或主题交给 Agent，并说明：

- 汇报类型：流程 / 培训 / 项目介绍 / 数据汇报 / 科普
- 页数或时长
- 正式文件放哪里
- 是否必须使用公司模板或 Logo

示例：

```text
用 $ppt-report-generator 把这份测试方案做成 10 页技术汇报 PPT。
沿用白底流程汇报风格，正式文件放 03-output，脚本和预览放 04-CODEX。
```

## 目录

| 路径 | 用途 |
|:---|:---|
| `SKILL.md` | 入口、流程、边界 |
| `references/visual-system.md` | 色板、字号、版式 |
| `references/deck-patterns.md` | 不同汇报类型的页面节奏 |
| `references/build-workflow.md` | `python-pptx` 生成与排错 |
| `examples/example-outline.md` | 10 页流程汇报示例大纲 |
| `scripts/validate_pptx.py` | 检查页数、占位词和文本 |
| `scripts/render_pptx.ps1` | 用 PowerPoint 导出逐页 PNG |
| `assets/company-logo.png` | 默认 Logo，可替换 |
| `assets/template_blank.pptx` | 可选空白母版 |

## 依赖

- Python 3.10+，`python-pptx`
- 导出 PNG 需要 Windows 上的 Microsoft PowerPoint

```powershell
python -m pip install python-pptx
```

## 输出边界

- 默认只输出可编辑 `.pptx`。
- 不主动生成 PDF、讲稿、一页纸或图片版。
- 旧版本不覆盖，版本号递增。
- 正式文件不进脚本、预览图和临时文件。

## 品牌与许可

代码与脚本采用仓库根目录的 MIT License。公司名称、Logo、水印等品牌元素不在 MIT 授权范围内，仅限获授权人员用于公司业务文档。没有品牌授权时，请替换或移除 Logo。
