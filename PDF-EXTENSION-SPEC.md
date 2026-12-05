# PDF 工具扩展规格：PDF→Word（高还原）+ PDF 原位编辑

| 项 | 值 |
|---|---|
| 版本 | **v1.1**（需求校准后修订） |
| 日期 | 2026-12-05 |
| 状态 | 待执行（供其他 agent 开工） |
| 前置项目 | `pdf-image-toolkit`（PDF 逐页转图片，已可运行） |
| 核心原则 | **高还原优先**：宁可不编辑，也不失真 |

### 变更记录

| 版本 | 变更 | 原因 |
|---|---|---|
| v1.0 | 初版：模块 B 设计为「文本擦除 + 原位重打」 | 假设用户要改字 |
| **v1.1** | **模块 B 改为「纯叠加式编辑」（插图/签名/章）**；文本替换移出 v1；Pillow 由可选转必需 | 用户确认：改动主要是插图片、插签名、插章，几乎不改字。叠加只新增对象、不动原内容，风险从「不可逆」降到「趋零」，实现量约减 60%（已实测验证，见 §6.1） |

---

## 1. 目标与非目标

### 1.1 目标

1. **PDF → Word**：日常文档转换后，视觉版式与原 PDF 高度一致（目标 ≥ 95% 页面像素级接近），且文字保持可选中、可少量修改。
2. **PDF 叠加编辑**：在 PDF 上插入图片 / 手写签名 / 印章（含骑缝章、批量盖章），保存后原有内容与公章**零损伤**。
3. **自用为主**：不追求商用级鲁棒性，追求「我的日常文档都能过」。

### 1.2 明确不做（v1 范围外）

- ❌ 扫描件 OCR（预留钩子，二期接 `scanned-pdf-ocr-pipeline`；用户确认扫描件不多）
- ❌ 流式重建转换（pdf2docx 仅在实验分支，不作交付路径）
- ❌ Word 级文本重排（PDF 固定版式，改字不回流是**设计取舍**，不是缺陷）
- ❌ **PDF 内改字**（v1.1 移出范围：需求是插图盖章，改字属另一类高风险操作，留实验分支）
- ❌ 云端转换 / 上传文件

### 1.3 关键取舍（必须写进 README，避免用户预期错位）

> 转换结果在 Word 里是「版式锁定」的：改字不会自动换行重排。这是为换取版式不失真而付出的代价。

---

## 2. 关键决策（ADR）

| # | 决策 | 理由 | 被否方案 |
|---|---|---|---|
| D1 | **版式搬运**（提取坐标 → Word 绝对定位），不做版式重建 | 重建必然失真；搬运的版式误差仅来自字体度量差异 | pdf2docx 流式重建：双栏/表格/公章必乱 |
| D2 | 用 **`w:framePr` 段落框架**承载文本，不用 DrawingML 文本框 | 框架内是**普通段落文字**，可选中可编辑、可搜可替换；文本框内文字编辑体验差 | 全用 textbox：不可搜、不可批量替换 |
| D3 | 页边距设为 **0**，分节页尺寸 = PDF 页尺寸 | 使 Word 坐标与 PDF 坐标 1:1 对应（1pt = 20 twip），无需补偿偏移 | 保留默认页边距：每页要算偏移，易错 |
| D4 | 矢量（公章/图章/装饰）**按区域光栅化**后插入 | Word 无对应矢量语义，逐条路径重建既不可能也不保真 | 不处理：公章丢失；整页光栅化：文字变图 |
| D5 | 图片取 **原始字节** 插入，不截图 | 保留原始分辨率与色彩空间 | `get_pixmap` 裁图：二次采样掉清晰度 |
| D6 | 编辑用 **叠加式插入**（新增图片 XObject），不做擦除 | 只增不改，原有内容与公章天然零损伤（已实测）；擦除重打不可逆且需字体/宽度适配 | 原 v1.0 的 redaction 方案：仅用于未来「改字」实验分支 |
| D7 | 一律 **另存为副本**，原文件只读 | 编辑属不可逆操作，必须可回滚 | 原地保存：一次失误毁原件 |
| D8 | 插图/盖章**只在 PDF 层做**，不在 Word 里做 | Word 导出 PDF 会重新渲染字体与公章，掉保真 | 转 Word → 插图 → 导回 PDF：字体与公章双重失真 |
| D9 | 任意角度旋转与白底去背用 **Pillow 预处理**，不硬塞进 PyMuPDF | `insert_image` 只接受 0/90/180/270 | 试图用矩阵变换：API 不暴露 |

---

## 3. 技术选型与许可证

| 组件 | 用途 | 许可证 | 状态 |
|---|---|---|---|
| PyMuPDF 1.26.7 | 提取坐标/文本/图片/矢量；PDF 叠加编辑 | **AGPL-3.0** 或商业授权 | 已装于 `D:/zhh-project/.tools/python` |
| python-docx | 生成 .docx | MIT | 待装 |
| Pillow | 任意角度旋转、白底去背、骑缝章切分、透明度 | HPND | **必需**（v1.1 起；仅 docx 转换不需要） |

**许可证结论**：自用不触发 AGPL 分发义务；仅当对外分发 EXE 时需开源或购买授权。**本项目当前已处于该状态，扩不扩展都一样**，不新增风险。

---

## 4. 目录与模块划分

```
pdf-image-toolkit/
├─ pdf2img_core.py          # 现有：转图片 + 去水印（不动）
├─ pdf2img_gui.py           # 现有：界面（追加两个 Tab，重构为视图类）
├─ pdf_convert_core.py      # 新增：PDF → DOCX 版式锁定引擎
├─ pdf_edit_core.py         # 新增：PDF 原位编辑引擎
├─ docx_layout.py           # 新增：docx XML 底层封装（framePr / 分节 / 图片锚定）
├─ font_map.py              # 新增：PDF 字体名 → 系统字体映射表
├─ selftest.py              # 现有：追加两个新模块的自测
└─ samples/                 # 新增：测试用 PDF（脱敏）
```

**分层约束**：GUI 只调 core，core 不 import tkinter（保证可 CLI 批处理、可单测）。

---

## 5. 模块 A：PDF → DOCX 版式锁定引擎

文件：`pdf_convert_core.py` + `docx_layout.py`

### 5.1 主流程

```
open(pdf)
 └ for each page:
    1. 读取页面尺寸 pt → 建分节（page w/h = pt*20 twip，四边 margin=0）
    2. 提取 span 列表（bbox / 文本 / 字体 / 字号 / 颜色 / 粗斜体）
    3. 判定表格区域（find_tables），命中则走表格分支
    4. 提取图片（xref → 原始字节 + 放置矩形）
    5. 提取矢量簇（get_drawings），按聚类决定「重建」还是「光栅化」
    6. 逐元素落位：framePr（文本）/ 锚定图（图片）/ 嵌入图（矢量光栅）
    7. 记录映射日志（字体替换、逾期元素、失败项）
save(docx) + 产出 conversion_report.json
```

### 5.2 坐标换算（唯一真相来源）

```
pt → twip : twip = round(pt * 20)
pt → EMU  : emu  = round(pt * 12700)
```

**必须集中在一个函数里**，禁止各模块自行换算（这是版式漂移的头号来源）。

### 5.3 文本落位（核心）

对每个 span 生成一个段落，注入 `w:framePr`：

```xml
<w:pPr>
  <w:framePr w:w="3840" w:h="240" w:x="1440" w:y="1440"
             w:hAnchor="page" w:vAnchor="page"
             w:wrap="none" w:hSpace="0" w:vSpace="0"/>
  <w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>
  <w:ind w:left="0" w:firstLine="0"/>
  <w:jc w:val="left"/>
</w:pPr>
```

要点（**每条都是踩过的坑**）：

1. `w:x / w:y` 单位是 **twip**，锚点 `page` 时从**纸张左上角**量起 —— 因此必须同时把页边距设 0，否则坐标整体偏移。
2. `w:w` 必须给足（建议 `span.width + 4twip` 余量），否则 Word 会**自动折行**，一条文本裂成两行。
3. 行距用 `lineRule="auto"` + `line` 按字号推导；用 `exact` 在部分字体下会裁掉上伸部。
4. 同一基线的多个 span 应**合并为一个段落**（用 tab 或空格定位），否则段落数爆炸、docx 变大且打开变慢。
5. 竖排文字（`flags` 含 rotate）单独走一条路径：`w:textDirection val="tbRl"`，v1 可先降级为图片块。

### 5.4 字体映射（失真的第二大来源）

```python
# PDF 字体名形如 "ABCDEE+SimSun" —— 前 6 位是子集前缀，必须剥掉
def clean_font_name(raw: str) -> str:
    return raw.split("+", 1)[1] if "+" in raw else raw
```

- 建立映射表 `font_map.py`：宋体/SimSun、黑体/SimHei、仿宋/FangSong、楷体/KaiTi、微软雅黑/Microsoft YaHei → 同名系统字体。
- 未命中时的兜底顺序：按 `serif/sans` 分类 → 按字形宽度近似 → 系统默认。
- **每次转换输出「字体替换清单」**，用户一眼看到哪几页可能跑版。

### 5.5 图片

```python
for img in page.get_images(full=True):
    xref = img[0]
    base = doc.extract_image(xref)          # 原始字节 + ext，别裁图
    for rect in page.get_image_rects(xref): # 同一图可多处放置
        paragraph 内插入图片，宽度/高度 = rect 尺寸，再用 anchor 绝对定位
```

图片建议用 **`wp:anchor` 浮动锚定**（不是 frame），因为图片常与公章重叠，需要 `allowOverlap="1"`、`behindDoc` 按 z 序设置。

### 5.6 矢量簇：重建 or 光栅化

判定规则（按顺序）：

1. 路径数 ≥ 30 且 bbox 面积 < 页面 25% → **当作图章/公章，整簇光栅化**（`clip=bbox, dpi=300, alpha=True`）。
2. 简单线框（路径数 ≤ 3，纯描边无色块）→ 可尝试用 Word 表格边框近似，**v1 直接光栅化，别硬转**。
3. 大范围背景色块 → 用页面底色矩形（Word 段落底纹）替代，避免插入巨图。

> 光栅化 DPI 固定 300（`config.RASTER_DPI`），保证打印不糊；PNG 保留透明通道。

### 5.7 表格

| 情况 | 处理 |
|---|---|
| `page.find_tables()` 命中且有清晰网格 | 生成**真正的 Word 表格**（可加行、可编辑），列宽按 bbox 比例分配 |
| 命中但单元格合并混乱 | 先尝试 merged cells；失败则整表按 span 落位（视觉对、结构平） |
| 未命中（无边框的三线表/伪表格） | 一律按 span 落位 |

**原则：版式正确 > 结构语义**。表格结构错了但看起来对，对自用是可接受的；反之不可接受。

### 5.8 分节与分页

- 每页一个 section，`section.start_type = WD_SECTION.NEW_PAGE`。
- 页尺寸 = PDF 页 pt × 20 twip；四边 margin = 0；页眉页脚距离 = 0。
- 页眉/页脚文本在 v1 **按页内坐标当正文落位**（视觉一致，语义丢失）。见 §12 待确认。

### 5.9 加密与异常

- `doc.needs_pass` → 提示输入密码（v1 只支持空密码或用户提供密码）。
- 单页失败不中断：捕获异常、记入 `conversion_report.json` 的 `failed_pages`，其余页照常输出。
- 报告字段：`page_count` / `span_count` / `frame_count` / `font_substitutions` / `rasterized_regions` / `tables` / `failed_pages` / `elapsed_ms`。

---

## 6. 模块 B：PDF 叠加式编辑引擎

文件：`pdf_edit_core.py`

> **v1.1 重大变更**：原「文本擦除 + 重打」方案取消。实际需求是插图片、插签名、插章，因此改为**纯叠加** —— 只在页面上新增图片对象，**不触碰任何既有内容**。风险从「不可逆损坏」降到「趋零」，实现量约减 60%。

### 6.1 为什么叠加是安全的（已实测，不是推断）

2026-12-05 实测（`D:\zhh-project\.tools\spike_overlay.py`）：往含矢量公章的 PDF 叠 2 张透明 PNG 后：

| 检查项 | 结果 |
|---|---|
| `page.get_text()` | **完全一致**（文字一个字节没变） |
| `len(page.get_drawings())` | 1 → 1（**矢量公章未减**） |
| `len(page.get_images())` | 0 → 2（新增 2 个图片对象） |
| `doc.page_count` | 1 → 1 |

原理：`insert_image` 是**新增 XObject 并压入内容流末尾**，既有内容流原封不动；而 `apply_redactions` 是**删除 + 重绘**，天然不可逆。这不是"小心一点就好"，是两种操作的机制差异。

### 6.2 功能清单（按优先级）

| # | 功能 | 优先级 | 实现要点 |
|---|---|---|---|
| B1 | 插入图片 / 手写签名 / 印章 | P0 | `page.insert_image(rect, stream=png, overlay=True)`；**原始字节直插，不重采样** |
| B2 | 定位：拖拽 + 九宫格锚点 + 精确坐标 | P0 | 锚点（左上/居中/右下等）+ 边距（mm/pt），避免每次手算坐标 |
| B3 | 缩放 / 等比锁定 | P0 | `rect` 即显示矩形，改 rect 不改像素 |
| B4 | 任意角度旋转 | P1 | Pillow 预旋转后合成（见 6.4）；`insert_image` 原生只支持 0/90/180/270 |
| B5 | 透明度 | P1 | 用 alpha 通道乘系数（见 6.4）；真公章常需 60–85% |
| B6 | 白底签名去背 | P1 | 阈值转透明 + 1px 羽化（见 6.6） |
| B7 | 骑缝章（跨页切分） | P2 | Pillow 切 n 份贴到相邻页（见 6.5） |
| B8 | 批量盖章（同位置套用到多份） | P2 | 批量事务，逐文件独立备份/校验 |
| B9 | 页面操作（增删/旋转/合并/拆分） | P2 | 沿用 PyMuPDF 原生能力 |
| B10 | 文本替换 | ❌ 移出 v1 | 保留实验分支，不在交付路径 |

### 6.3 坐标与 API 要点

```python
page.insert_image(
    fitz.Rect(x0, y0, x1, y1),   # pt，原点在页面左上角
    stream=png_bytes,            # 原始 PNG（含 alpha）
    overlay=True,                # 叠在既有内容之上（章压字）
    rotate=0,                    # 只接受 0/90/180/270
)
```

1. `rect` 是**显示尺寸**，与图片像素无关；缩放只影响显示，不会降低清晰度。
2. `overlay=True` 必须在内容流末尾追加，才能压在文字上；`False` 会垫到背景。
3. 后插入的图覆盖先插入的图 —— **z 序 = 插入顺序**，多枚章要按期望叠放顺序插入。
4. 插入前先把图**统一转成 RGBA PNG**，PDF 不支持 WebP；JPG 无 alpha（白底会盖住文字）。

### 6.4 任意角度旋转 + 透明度（Pillow 预处理）

```python
from PIL import Image
img = Image.open(src).convert("RGBA")

# 任意角度旋转（expand 必需，否则边角被裁）
if angle % 360:
    img = img.rotate(-angle, expand=True, resample=Image.BICUBIC)

# 透明度：整图 alpha 乘系数，保留原有 alpha 形状
if opacity < 1.0:
    a = img.getchannel("A").point(lambda v: int(v * opacity))
    img.putalpha(a)

img.save(tmp_png_path, "PNG")   # 必须是 PNG，否则丢 alpha
```

> 注意 `rotate` 的符号：PIL 逆时针为正，PDF 坐标系与之不同，实测后用固定偏移校正（写成常量，别散落在代码里）。

### 6.5 骑缝章

1. 输入：章图 + 跨页数 `n` + 每页露出宽度 `w`。
2. `PIL.crop` 按宽度均分切成 n 份（第 i 份的左边 = i*w）。
3. 依次贴到第 i 页：`y` 固定，`x` 分别靠左/右页边（奇偶页镜像，双边骑缝要翻转）。
4. 输出后建议拼一张预览图，肉眼确认章纹是否连贯 —— 自动判定不可靠，不要假装能自动。

### 6.6 白底签名去背

```python
px = img.load()
for y in range(h):
    for x in range(w):
        r, g, b, a = px[x, y]
        if r > 240 and g > 240 and b > 240:   # 近白 → 透明
            px[x, y] = (r, g, b, 0)
```

**不要上 AI 抠图**：签名图是白纸黑字，阈值足够，模型只会引入边缘毛刺和额外依赖。边缘 1px 做 alpha 渐变更自然。

### 6.7 安全机制（硬性要求，不得省略）

1. 编辑前 `shutil.copy2` 生成 `.bak`；操作在临时文件上进行。
2. 保存后重新 `fitz.open` 校验，**四项全过才算成功**：
   - 能打开、页数一致
   - `sha256(page.get_text())` **与编辑前完全一致**（证明没误删文字）
   - `len(page.get_drawings())` 不减（证明公章没被破坏）
   - `len(page.get_images())` == 原有 + 插入次数（证明插入生效）
3. 校验通过才 `os.replace`；失败恢复备份并抛错，**不留半截文件**。
4. 源文件句柄全程只读；界面显式提示「原文件未改动」。
5. 批量模式逐文件独立事务。

### 6.8 公章保护（遗留约束）

即使 v1 不做擦除，任何未来引入的擦除路径都**必须**显式传：

```python
page.apply_redactions(
    images=fitz.PDF_REDACT_IMAGE_NONE,
    graphics=fitz.PDF_REDACT_LINE_ART_NONE,   # 关键：矢量公章不受影响
    text=fitz.PDF_REDACT_TEXT_REMOVE,
)
```

默认 `apply_redactions()` 会连带删除图片和线条 —— 这是公章被毁最常见的原因。

### 6.9 与 Word 路线的分工（务必写进 README）

- **插图 / 签名 / 盖章，永远在 PDF 层做**。转成 Word 再插图、再导回 PDF，会经历一次重新渲染：字体度量变、公章被重采样，保真度两头掉。
- **Word 路线只在一种情况用**：对方需要一份「能用 Word 打开并继续编辑」的文件。
- 正确心智模型：`PDF 转 Word` 是**出口格式转换**，不是编辑工作台。

---

## 7. 模块 C：界面集成

- 现有单窗口改为 `ttk.Notebook` 三个 Tab：`转图片` / `转 Word` / `插入签名盖章`。
- **盖章 Tab 的交互骨架**（这块决定好不好用，比算法重要）：
  1. 左：页面缩略图列表；中：当前页预览画布（Canvas，按页尺寸等比缩放）。
  2. 在画布上**点击落图**，落点即图片中心；拖拽移动、滚轮缩放、右键删除。
  3. 右侧属性面板：锚点九宫格、边距（mm）、宽高、旋转角、透明度、z 序。
  4. 「设为常用位置」→ 记住坐标，下次一键套用（日常盖章高度重复，这条最省时间）。
  5. 批量：勾选多份 PDF → 套用同一组印章配置 → 逐份事务处理。
- 复用现有 `threading + queue` + `after(100)` 轮询模式（**已在 pdf2img_gui.py 验证**，不要改成 asyncio）。
- 转换/编辑均需：进度条、可取消（`cancel_flag`）、完成弹窗给出报告路径。
- 拖放沿用 `windnd`（可选依赖，缺失时按钮添加仍可用）。

---

## 8. 保真度评测（必须自动化，不能靠肉眼）

### 8.1 结构断言（可全自动）

- docx 解压后：`page_count(docx) == page_count(pdf)`
- `frame_count >= span_count * 0.95`（框架数不应显著少于文本块）
- 每个 section 的 `pgSz` 与 PDF 页尺寸误差 ≤ 1 twip
- `font_substitutions` 清单为空（或已人工确认）

### 8.2 视觉比对（半自动）

```
1. PyMuPDF 渲染 PDF 页 → a.png @150dpi
2. 用 Word/LibreOffice 将 docx 转回 PDF → 渲染 → b.png
3. 计算 SSIM / 像素差：目标 ≥ 0.95；单页 bbox 偏移 ≤ 2pt
```

> 若本机无 Word/LibreOffice，第 2 步降级为人工抽检 20 份样张，并在报告中标注「视觉比对未自动化」。
> **诚实边界**：不同渲染引擎对同一字体的度量不同，1–3pt 级差异属正常，**不要承诺像素级一致**。

---

## 9. 验收标准（Definition of Done）

| 项 | 通过条件 |
|---|---|
| A 转换 | 20 份日常 PDF，≥ 18 份评分 ≥ 0.95；无一份出现「Word 提示修复/损坏」 |
| A 文字 | 中文不乱码、不整体变宋体；粗斜体与上下标保留 |
| A 表格 | 有边框表格 ≥ 80% 转为真表格；无边框表格版式不错位 |
| A 公章 | 所有样张公章/图章完整、无锯齿（300dpi）、位置不偏 |
| B 叠加无损 | 插入后 `sha256(page.get_text())` 与原件一致；`get_drawings()` 不减；页数不变；图片对象数 = 原有 + 插入次数 |
| B 位置精度 | 印章显示 bbox 与目标 rect 偏差 ≤ 1pt；90/180/270 与任意角度旋转均无裁边 |
| B 签名质量 | 白底签名去背后无白框、无锯齿；印章半透明时文字仍可辨 |
| B 安全 | 人为中断/写盘失败时，原件与备份均完好，无半截文件 |
| 性能 | 20 页 A4 文档转换 ≤ 30s；插入 3 张图保存 ≤ 3s |

---

## 10. 里程碑与任务拆分（可并行分派）

| 里程碑 | 内容 | 产出 | 依赖 | 可并行 |
|---|---|---|---|---|
| **M1 坐标层** | `docx_layout.py`：pt→twip/EMU、framePr 注入、零边距分节 | 单测通过：坐标换算与 XML 结构 | 无 | ✅ 起点 |
| **M2 文本落位** | span 提取 → 合并同基线 → 落框；`font_map.py` | 纯文本 PDF 转换可用 | M1 | 与 M3 并行 |
| **M3 非文本元素** | 图片锚定、矢量光栅化、表格双路径 | 图文混排 PDF 转换可用 | M1 | 与 M2 并行 |
| **M4 叠加编辑** | `pdf_edit_core.py`：B1–B8（插图/定位/旋转/透明度/去背/骑缝章）+ 安全机制 | 叠加自测通过（文字哈希不变） | 独立 | ✅ 可与 M2/M3 并行 |
| **M5 界面与打包** | 三 Tab 重构、进度/取消、`build_exe` 适配 | 可双击运行 | M2,M3,M4 | ❌ 收口 |
| **M6 评测** | 20 份样张跑分、报告、调参 | 评分报告 + 参数定版 | M5 | ❌ 收口 |

**建议执行顺序**：M1 → (M2 ∥ M3 ∥ M4) → M5 → M6。

### 10.1 给执行 agent 的开工指令（可直接粘贴）

```
项目：D:\zhh-project\pdf-image-toolkit
规格：PDF-EXTENSION-SPEC.md（先完整读，尤其 §2 决策、§5.3 framePr 要点、§6.3 安全机制）
解释器：D:\zhh-project\.tools\python\python.exe（Python 3.11.18，已装 pymupdf 1.26.7 / pillow 13.0.0 / python-docx 1.2.0 / windnd）
要求：
1. 先按 superpowers 出实施计划，再红绿 TDD，禁止先写实现后补测试
2. 只做 M1+M2，不碰 GUI、不碰编辑模块
3. core 层不 import tkinter；所有坐标换算只走 docx_layout 一个函数
4. 每完成一个里程碑，先跑 selftest.py 全绿再继续
5. 不改动 pdf2img_core.py 现有行为（回归必须保持 SELFTEST OK）
```

---

## 11. 风险清单

| 风险 | 影响 | 应对 |
|---|---|---|
| Word 对 frame 内文本重新度量 | 1–3pt 偏移、偶发折行 | 框宽 +4twip 余量；验收阈值定 2pt；接受微差 |
| 字体缺失导致整体跑版 | 严重 | 字体映射表 + 替换清单 + 缺字体时提示安装 |
| 无边框/伪表格识别失败 | 表格结构错 | 直接按 span 落位（视觉优先） |
| span 过多导致 docx 巨大 | 打开慢（>10s） | 同基线合段；上限保护（单页 > 5000 span 则整页光栅化） |
| `apply_redactions` 误删公章 | 不可逆 | v1 已不做擦除；未来若引入，强制传 `images/graphics=NONE` 并校验 drawings 数 |
| 插入时用 JPG 而非 PNG | 白底盖住正文 | 入口统一 `convert("RGBA")` 后存 PNG；JPG 输入自动走 §6.6 去背 |
| 印章图带白框/毛边 | 观感差、遮字 | 去背 + 1px 羽化；提供预览确认 |
| 任意角度旋转符号搞反 | 章歪向镜像方向 | PIL 逆时针为正，与 PDF 坐标系不同；写成常量并加单测 |
| 骑缝章切分错位 | 章纹断裂 | 提供拼接预览，人工确认；不声称自动可用 |
| AGPL 分发 | 合规 | 自用不受限；对外分发前评估开源或买授权 |
| 扫描件（无文本层） | 转换出空文档 | 转换前检测 `page.get_text()` 为空即提示「扫描件，需 OCR」，不静默产出 |

---

## 12. 待确认项（不阻塞，先按默认值执行）

| # | 问题 | 默认假设 |
|---|---|---|
| ~~Q1~~ | ~~扫描件比例~~ | ✅ **已确认（2026-12-05）：扫描件不多**，v1 只做检测提示不做 OCR |
| ~~Q5~~ | ~~编辑需求是改字还是插图~~ | ✅ **已确认：主要是插图片、签名、章**，故模块 B 改为叠加式；改字移出 v1 |
| Q2 | 页眉页脚是否需要 Word 语义（可单独编辑、自动页码） | 否，按正文坐标落位即可 |
| Q3 | 目标 Word 版本 | Word 2016+ / WPS 兼容（framePr 全版本支持） |
| Q4 | 是否需要命令行批处理 | 是，core 全部支持无 GUI 调用 |
| Q6 | 印章/签名素材是透明 PNG 还是白底 JPG/照片 | 默认按白底处理（自动去背）；有透明 PNG 则直接用 |
| Q7 | 是否需要「批量套用同一印章位置」 | 是，按 GUI 交互 §7 第 4–5 条实现 |

---

## 13. 附录：API 速查

```python
# 页面
page.rect                     # 页面尺寸（pt）
page.get_text("dict")         # blocks → lines → spans（bbox/text/font/size/color/flags）
page.get_text("words")        # 已有：水印匹配用
page.get_images(full=True)    # [xref, smask, w, h, bpc, cs, ...]
doc.extract_image(xref)       # {image: bytes, ext: "png"} 原始字节
page.get_image_rects(xref)    # 放置矩形列表（同一图可多处）
page.get_drawings()           # 矢量路径集合（公章检测依据）
page.find_tables()            # 表格识别（1.23+）
page.get_pixmap(clip=rect, dpi=300, alpha=True)   # 区域光栅化
page.add_redact_annot(rect)
page.apply_redactions(images=..., graphics=..., text=...)
fitz.Font(name).text_length(s, size)   # 宽度测量（改字实验分支用）
```

```python
# 叠加编辑（模块 B 主路径）
page.insert_image(rect, stream=png, overlay=True, rotate=0)  # rotate 仅 0/90/180/270
page.insert_image(rect, filename="seal.png", overlay=True)
doc.insert_pdf(other_doc)        # 合并
page.set_rotation(90)            # 页面旋转
```

```python
# Pillow 侧（旋转 / 透明度 / 切分 / 去背）
Image.open(p).convert("RGBA")
img.rotate(-angle, expand=True, resample=Image.BICUBIC)
img.getchannel("A").point(lambda v: int(v * opacity))   # 透明度
img.crop((i*w, 0, (i+1)*w, h))                          # 骑缝章切分
```

```python
# python-docx 侧
doc.sections[0].page_width = Twips(...)
doc.add_section(WD_SECTION.NEW_PAGE)
paragraph._p.get_or_add_pPr()   # 注入 framePr 的入口
doc.add_picture(io.BytesIO(raw), width=..., height=...)
```

**python-docx 不原生支持 framePr / 浮动锚定**，全部通过 lxml 直接操作 XML（`docx_layout.py` 负责封装），这是本方案唯一的「非标准用法」，必须写好单测。

---

*本文档由 AI 生成，技术方案与许可证判断请以实际测试结果及官方许可条款为准。*
