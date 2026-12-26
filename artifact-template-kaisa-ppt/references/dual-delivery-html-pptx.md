# 40–120 页长卷汇报双交付（HTML 放映级长卷 + 双轨 PPTX）

> 原独立技能「地产汇报双交付」已并入佳兆业汇报主技能。当需要交付 30–120 页定制视觉提案（如前策定位、大型城市更新路演、顶豪故事线提案），既要现场高保真放映（HTML / 整页高清图版 PPTX），又要提供可编辑文字版 PPTX 及 Playwright 逐页截图溢出验收时，按本规范执行。
> 若任务明确套用**佳兆业集团固定暖橙黄母版**（开盘定价、经营复盘、常规推售汇报），直接走主技能原生 `.pptx` 通道，不绕 HTML 双交付。

## 一、反 AI 网页卡片墙与图文并茂硬红线

1. **图文/图表承载率 ≥ 85%，严禁连续两页纯文字砖块**：空间议题（城市坐标、微观四至、控规指标、竞品分布、总平动线、户型平面、楼层视野）必须嵌真实卫星底图、政府批复控规原图、项目图纸或实景照（主图区占版心 `55%–65%`，严禁缩成角落邮票小图，严禁用 AI 概念航拍冒充真实区位图）；数据议题嵌 SVG 数据图、阶梯价差、去化进度条或无网格三线表；**严禁连续 2 页仅由 `cards` / `bullets` 构成**。
2. **五禁去 AI 排版味**：① `cards` 块全稿占比 `<15%`，禁 `2×2 / 3×2` 灰白底圆角卡片墙与 `01/02/03` 砖块阵；② 禁 CSS 后台风 `border-left: 4px solid` 左粗竖条色块与满屏胶囊 badge；③ **全稿零容忍任何 Emoji 图标（`📊🎯🚀💡`）**；④ 10 类页面原型（`hero / evidence / map / human / mechanism / comparison / product / economics / timeline / decision`）相邻页错开切换，禁连续同构分栏；⑤ 清除 PowerPoint 默认蓝白斑马纹表格样式。
3. **地产一线专业语感**：主标题直接亮带刺判断或量化结论（禁栏目名占主标题、禁无数字四字口号）；删除`赋能、抓手、闭环、势能、不是……而是……、本页旨在`等 AI 腔与风控审计免责套话。

## 二、标准七步工程链路（内容与版式分离）

### 1. 同源内容数据（`内容页.py`）
每页一个 dict，每个 block 渲染时必须包一层 `<div class="blk" data-bi="{i}">` 作为坐标测量锚点：
```python
{
    "id": "P07", "section": "market", "proof": "market-trend",
    "role": "prove", "proto": "map",
    "kicker": "第一章 · 项目本体与城市坐标",
    "title": "踩在老城熟人置换圈与高薪购买力外溢带交汇点，抗跌底盘扎实",
    "lead": "东接成熟商务区、西连老城居住带，双轨交汇打通历史断头路。",
    "blocks": [
        {"t": "figure", "src": "assets/real_satellite_annotated.jpg", "caption": "真实卫星底图与四至路网矢量标注"},
        {"t": "table", "head": [...], "rows": [...], "hi": 2}
    ],
    "foot": "01 项目本体", "note": "指标依据区政府正式批复文件", "紧凑": False
}
```
推荐 block 集合：`figure / svg / table / bars / stats / comparison / timeline / chain / kv / quote / bullets / cards（严控比例）`。

### 2. HTML 舞台生成器（`生成汇报HTML.py`）
- **1920×1080 固定舞台**：每页 `<section class="slide" id="P01" data-section data-proto>`；支持方向键 / 空格 / Home / End / URL hash 翻页，`P` 键切换全屏等比缩放 `scale(min(vw/1920, vh/1080))`。
- **防“上半页挤满、下半页空洞”**：`.content{display:flex;flex-direction:column;gap:28px;flex:1;min-height:0}`；仅对可伸展主证据块（`figure / table / kv / bars`）加 `.blk.grow{flex:1 1 auto}`（`.tb td{vertical-align:middle}`），切勿给 `note / quote` 加 `grow`。
- **零外部 CDN 依赖**：字体走本机系统栈（`PingFang SC / Microsoft YaHei`），Logo 在 `:root{--logo:url(...)}` 定义一次供页脚复用；支持 `?shot=1` 关缩放与导航条供截屏。

### 3. Playwright 逐页截图与实测坐标导出（`验收截屏.py`）
- 用 JS 一次性取相对所属 `.slide` 的坐标（`const rr=(el,base)=>{const r=el.getBoundingClientRect(),b=base.getBoundingClientRect();return [r.x-b.x,r.y-b.y,r.width,r.height];};`），严禁用 `bounding_box()` 相减。
- **三条溢出硬检查**：① `.content` 内最后一个实际子元素底边 `<=` 页脚顶边（不要直接量 `.content`）；② `content.scrollHeight <= content.clientHeight`；③ 非 SVG 子元素 `scrollWidth <= clientWidth`（跳过 `namespaceURI` 含 `svg` 节点）。溢出页优先挂 `.slide.compact` 收紧间距与图高。

### 4. 双轨 PPTX 导出（`生成PPTX.py`）
- **`项目名_放映版.pptx`**：每页铺 `1920×1080` 高质量 JPEG（`quality=90`）满版 `13.333×7.5 in`，标题与口径写入备注栏，像素级锁死设计质感；
- **`项目名_可编辑版.pptx`**：按实测坐标（`1 px = 1/144 in`，字号 `1 px = 0.5 pt`）映射原生文本框 + 去默认样式三线表 + 高清图纸/SVG 图元。

### 5. 彻底剥离 PowerPoint 默认蓝白表格样式
```python
NO_STYLE_NO_GRID = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
tbl_pr = table._tbl.tblPr
tbl_pr.set("firstRow", "0"); tbl_pr.set("bandRow", "0")
for old in tbl_pr.findall(qn("a:tableStyleId")):
    tbl_pr.remove(old)
tbl_pr.append(parse_xml(f'<a:tableStyleId {nsdecls("a")}>{NO_STYLE_NO_GRID}</a:tableStyleId>'))
```
单元格清底纹（`fill.background()`），表头底边 `0.8 pt` 实线、数据行 `0.5 pt` 浅灰横线；数值右对齐、文本左对齐。本机预览统一使用 **WPS**。

### 6. 文件卫生与验收记录
- 遍历外接移动硬盘 `/Volumes/阿海/` 时过滤 `._*` AppleDouble 文件；
- `成品验收.json` 路径相对基准目录填写，页图按 `1..N` 连续编号并记 SHA256，抽检缩略图总览与关键页原图无错字、无卡片墙、无压页脚后交付。
