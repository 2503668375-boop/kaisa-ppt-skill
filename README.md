# 佳兆业通用汇报

用佳兆业公司模板制作**可编辑 PowerPoint** 和**一张 A4 宋体简报**。深度适配地产营销/定价/定位及集团各条线经营汇报。当前发布版本 **v4.5**，默认采用**标准橙色首尾 + 佳兆业暖橙黄渐变底图内页**（**1.8 MB 干净母版壳**），附一键抽壳脚本（`init_deck.py`）、首尾页与页码核对脚本（`check_bookends.py`，支持跳过章节过渡页）、全稿自动体检脚本（`check_deck.py`），以及 Mac 导出 A4 一页纸的宋体字体配置。

本版重点升级**PPT 排版去 AI 味、图文并茂硬标准**与**地产操盘汇报规范**：① 确立**反 AI 排版五禁与图文承载率 ≥ 85% 硬指标**（[版式与反 AI 排版规范](artifact-template-kaisa-ppt/references/design.md)）——严禁纯文字砌墙页、网页风圆角卡片墙、CSS 左粗竖条色块、Emoji 装饰与连续同构分栏，空间与现场议题强制采用真实图纸/实拍/原生图表主证；② 新增 [地产营销、定价与定位操盘规范](artifact-template-kaisa-ppt/references/real-estate-playbook.md)，固化开盘定价十步骨架、双场景定价口径（内部 PPT 算实收底账 vs OA 签呈报备案均价）、竞品三层去水分穿透（官宣/实认/网签）、冻资挤马甲与房源落位推导；③ 升级 [文字表达与去 AI 味规范](artifact-template-kaisa-ppt/references/writing.md) 与 `check_deck.py`，砍掉自我解释型废话导语、锚定地产专业术语，自动拦截 Emoji、纯文字砌墙、圆角卡片墙、指标冒号后漏填数值、AI 黑话/售楼书串台词、KPI 碎单位框及超重未压缩原图。延续暖橙黄渐变底图与[市场竞品四页变奏标准版式](artifact-template-kaisa-ppt/references/market-and-competitor-layouts.md)。

## 下载与安装

复制下面这句话，发给 **WorkBuddy 或 Codex**：

```text
请从 https://github.com/2503668375-boop/kaisa-ppt-skill/tree/main/artifact-template-kaisa-ppt 下载完整的「佳兆业通用汇报」技能，安装到当前工具的个人技能目录，并确认可以调用。
```

**第一次使用**，附上材料，再说一句：

> 用佳兆业通用汇报技能，把附件做成给集团高管看的经营汇报 PPT，并附一张 Word 一页纸。

<details>
<summary>需要手动安装时</summary>

[下载 v4.5 已发布技能包（ZIP）](https://github.com/2503668375-boop/kaisa-ppt-skill/releases/download/v4.5/artifact-template-kaisa-ppt-v4.5.zip)。按所用工具的说明安装：[WorkBuddy 本地技能包](https://www.codebuddy.cn/docs/workbuddy/From-Beginner-to-Expert-Guide/Function-Description/Skills-Market) · [Codex 个人技能目录](https://learn.chatgpt.com/docs/build-skills#where-codex-loads-local-skills)。

</details>

[![佳兆业集团 2026 中期业绩研读：合约销售从 20.03 亿元升至 115.14 亿元，集团确认收入从 37.01 亿元降至 21.97 亿元。点击阅读案例。](demo/interim-2026/cover.png)](demo/interim-2026/briefing.pdf)

**阅读案例**　[8 页汇报 PDF](demo/interim-2026/briefing.pdf)　·　[下载可编辑 PPTX](demo/interim-2026/briefing.pptx?raw=true)　·　[一页纸 PDF](demo/interim-2026/one-page.pdf)　·　[下载 Word](demo/interim-2026/one-page.docx?raw=true)

## 25 页经营分析长稿

[阅读 25 页 PDF](demo/interim-2026/operating-review-25.pdf) · [下载可编辑 PPTX](demo/interim-2026/operating-review-25.pptx?raw=true)

这份长稿沿用公司标题和概论的位置。同一章节内，读者查收入降在哪里，可以直接对照各业务的金额和原因；要理解毛利怎样变为经营亏损，可以顺着各项增减读到结果；要比较两期利息的去向，可以同时看资本化与计入当期损益的金额。可[对照第 12 至 14 页实图](artifact-template-kaisa-ppt/references/visuals/long-report-sequence.jpg)，也可[从第 12 页开始阅读](demo/interim-2026/operating-review-25.pdf#page=12)。

## 销售回升，收入为何回落？

本例模拟**集团高管经营复盘**，依据公开中报编制。上半年，佳兆业连同合营及联营公司的合约销售额同比增长 **474.8%**。同期集团确认收入下降 **40.6%**。签订销售合同和交付物业入账发生在不同环节。本期交付面积由约 11 万平方米降至约 9 万平方米，交付物业售价也较低，物业销售收入因此减少 **13.75 亿元**，约占集团收入降幅的九成。[港交所披露的《佳兆业集团 2026 中期报告》，第 8、10—11 页](https://www1.hkexnews.hk/listedco/listconews/sehk/2026/0929/2026092901824_c.pdf)

**同一份中报，各页按实际内容编排。** 第 3 页要看销售集中在哪里，用区域占比和明细表回答；第 4 页要讲清交付怎样进行，用时间线标出客服筹备、工程验收和业主收楼，配图展示陪验动作；第 5 页要找出收入下降的原因，用两期柱图比较各项业务，旁表列出具体差额。点击下图可放大内页。

<a href="demo/interim-2026/regional-sales.png"><img src="demo/interim-2026/regional-sales.png" alt="第3页，大湾区合约销售占97.3%，左侧为深圳福田佳兆业中心街景" width="49%"></a> <a href="demo/interim-2026/handover.png"><img src="demo/interim-2026/handover.png" alt="第4页，交付筹备、模拟验收及业主陪验三阶段，配图为AI生成的业务场景示意" width="49%"></a>

<details>
<summary><strong>展开预览 · 物业销售收入减少了多少</strong></summary>

[![第5页，两期收入分项比较：物业销售收入减少13.75亿元，约占集团收入降幅的九成](demo/interim-2026/revenue.png)](demo/interim-2026/briefing.pdf#page=5)

第 6 页解释为何毛利率提高至 **25.8%**，集团仍录得亏损。第 7 页区分经营现金流与期末余额，上半年经营活动由净流入 **1.37 亿元** 转为净流出 **2.34 亿元**，6 月末非受限现金及银行结余为 **3.72 亿元**。

</details>

<details>
<summary><strong>展开预览 · 同一组数据怎样写成一页纸</strong></summary>

一页纸按销售与交付、毛利与亏损、现金与短债分节。正文用宋体小四、固定 18 磅行距，关键判断加粗。

<a href="demo/interim-2026/one-page.pdf"><img src="demo/interim-2026/one-page.png" alt="佳兆业集团 2026 年中期经营业绩 A4 单页实际渲染" width="550"></a>

</details>

本案例依据集团公开披露编制，供演示汇报方法使用。金额以人民币列示。正式披露见[中期业绩公告（8 月 31 日）](https://www1.hkexnews.hk/listedco/listconews/sehk/2026/0831/2026083102314_c.pdf)和[中期报告（9 月 29 日）](https://www1.hkexnews.hk/listedco/listconews/sehk/2026/0929/2026092901824_c.pdf)。

区域实景由 Himleion Waong Ning 于 2024 年 3 月拍摄，采用 CC0 许可。陪同验房图为 AI 生成的业务场景示意，图注已标明。[深圳福田佳兆业中心原图及许可](https://commons.wikimedia.org/wiki/File:SZ_深圳_Shenzhen_福田_Futian_深南中路_Shennan_Middle_Road_March_2024_R12S_02.jpg)

## 同一组资料，按汇报对象取舍

| 本次给谁看 | 正文优先回答什么 |
| --- | --- |
| 董事局主席 | 核心经营结果如何，影响全局的判断是什么，哪些重大事项确需决定。 |
| 高管 | 分管目标差在哪里，主要原因和经营影响是什么，哪些资源或跨部门事项需要协调。 |
| 业务口内部 | 谁做什么，按什么口径和时点交付，出现例外怎样处理和交接。 |
| 对外 | 对方需要了解什么、配合什么。面向投资者按公开披露口径，面向合作方讲双方交付，面向客户讲服务与权益。 |

按本次会议、原案和实际职责确定主读者，具体岗位沿用公司已有称谓。投资、酒店、文商旅及其他业务或职能都可使用。每页单独判断是否配图、图要讲什么、从哪里取得。标的现状可查尽调实图，酒店接待可用现场动线，文商旅方案可用场地总图或拟议布置。缺少合适实图时，按本页问题制作自然可信的场景、机制或方案示意。[受众与使用场合](artifact-template-kaisa-ppt/references/report-options.md) · [逐页配图方法](artifact-template-kaisa-ppt/references/composition-detail.md#业务配图)

[技能入口](artifact-template-kaisa-ppt/SKILL.md)　·　[固定模板清单](artifact-template-kaisa-ppt/references/fixed-templates.md)　·　[紧凑 Word 母版](artifact-template-kaisa-ppt/assets/one-page-report.docx?raw=true)　·　[经营汇报写法](artifact-template-kaisa-ppt/references/decision-and-marketing-brief.md)
