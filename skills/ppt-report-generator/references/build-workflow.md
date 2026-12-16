# PPT 生成工作流

## 1. 画布

```python
from pptx import Presentation
from pptx.util import Inches

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
```

## 2. 最小对象集

一套技术汇报 PPT 通常只需要这些原生对象：

- 文本框：标题、副标题、正文、页脚、页码
- 矩形 / 圆角矩形：卡片、面板、结论条
- 三角形：流程箭头
- 直线：分隔线、时间轴、温度廓线
- 表格：范围、类型、判定、对比
- 六边形 / 圆形：机制示意

不要用整页截图替代流程和表格。

## 3. 关键写法

### 文本框

```python
box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
tf = box.text_frame
tf.word_wrap = True
tf.margin_left = 0
tf.margin_right = 0
tf.margin_top = 0
tf.margin_bottom = 0
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
p = tf.paragraphs[0]
run = p.add_run()
run.text = "标题"
run.font.name = "微软雅黑"
run.font.size = Pt(21)
run.font.bold = True
```

### 圆角矩形

PowerPoint 的 `ROUNDED_RECTANGLE` 默认圆角很大。需要显式设置 `adjustments[0]`：

```python
shape = slide.shapes.add_shape(
    MSO_SHAPE.ROUNDED_RECTANGLE,
    Inches(x), Inches(y), Inches(w), Inches(h)
)
shape.adjustments[0] = 0.12
```

- 大面板：`0.03～0.06`
- 流程卡：`0.10～0.15`
- 胶囊编号：`0.50`

### 箭头

```python
arrow = slide.shapes.add_shape(
    MSO_SHAPE.ISOSCELES_TRIANGLE,
    Inches(x), Inches(y), Inches(0.16), Inches(0.18)
)
arrow.rotation = 90
```

### 表格

不要依赖默认表格样式。逐格设置：

- 表头浅蓝底、深海军蓝粗体
- 正文白 / `F8FAFC` 隔行
- `CBD5E1` 细线
- 行高按最长文本估算，不要让最后一行被底部面板压住

## 4. 页头与页脚

固定结构：

- 标题：`0.67, 0.31`，21pt，深海军蓝粗体
- 副标题：`0.69, 0.77`，9.75pt，灰色
- 分隔线：`y=1.08`，`CBD5E1`
- Logo：右上，宽约 3.3 in
- 页脚：左下，8.25pt，灰色
- 页码：右下，两位数字

## 5. 常见排错

| 现象 | 原因 | 处理 |
|:---|:---|:---|
| 圆角大得异常 | 用了默认圆角 | 设置 `adjustments[0]` |
| 表格压住底部面板 | 行高总和超了 | 先算总高，再定面板 y |
| 标题与图例碰撞 | 同一水平带放了两层信息 | 图例上移或图形下移 |
| 中文变宋体 | 只设了拉丁字体 | 同时写 `a:ea` / `a:cs` 的 typeface |
| 文字被裁 | 固定框太小 | 拆页或降低内容密度 |
| 整体像海报 | 大面积色块 / 渐变 | 回到白底、细边框、留白 |

## 6. 渲染与检查

```powershell
python scripts/validate_pptx.py deck.pptx
powershell -File scripts/render_pptx.ps1 -Pptx deck.pptx -OutDir preview
```

先看页数、文本顺序和占位词，再逐页看 PNG。不要只看缩略图。
