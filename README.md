# QwenWork Skills

个人沉淀的 QwenWork（千问办公）Agent Skills 集合。

## Skills

### policy-diff-comparison（制度修订比对）

逐条比对SCC等大型企业的制度/管理办法新旧版本（旧版 PDF vs 修订稿 DOC/DOCX），输出带变更类型、新旧条款内容、变化要点的 Excel 差异对照表。

**适用场景**：用户提供"旧制度 PDF + 修订稿 Word"，要求"逐条比对变化""输出比对差异 Excel"。

**工作流**：

```
提取文本(旧PDF + 新Word) → 逐条比对 → 生成Excel(两个Sheet) → 验证 → 交付
```

1. **提取 PDF 文本**：`scripts/extract_text.py`（pypdf，自动过滤电子水印行）
2. **提取 Word 文本**：macOS 用 `textutil -convert txt`（.doc/.docx 均可）
3. **逐条比对**：按章节→条款编号对应，识别变更类型（新增/删除/修改/合并/移章/编号调整/保留等），记录变化要点
4. **生成 Excel**：`scripts/make_excel.py`（从 JSON 生成"逐条差异对照表 + 章节结构对照"两个 Sheet，按变更类型着色）
5. **验证交付**：openpyxl 读回校验后交付

**已沉淀案例**：

- 《SCC物资储备和库存管理办法》2022 → 2026.8.3 修订稿
- 《SCC物资非招标采购管理办法》2025 试行 → 2026.8.11 修订稿
- 《SCC紧急采购管理办法》2024 → 2026.8.3 修订稿

### photo-to-isometric-poster（照片转 Isometric × 达芬奇美学海报）

输出「达芬奇 × isometric 等距 × 日系清透美学」照片转高级设计海报的完整生图提示词模板（VOL.401）：3:4 竖版上下 1:1 分栏，上半保留原图，下半 isometric 等距重构主体并融入主题意象，配达·芬奇手稿式研究痕迹、高明度日系配色与哑光材质。

**适用场景**：用户要求把照片做成高级设计海报、提到 isometric/等距风格、达芬奇手稿风、宜家说明书风，或说"用上次那套提示词/用 VOL.401"。

**说明**：模板面向支持"参考图 + 文本提示"的生图工具（GPT-4o 图像生成、Midjourney 等），每张照片单独生成一张海报，按原文输出不做改写。经 skill-creator-claude 完整对比评估：带技能通过率 100% vs 无技能基线 42%。

## 使用方式

在 QwenWork 中安装技能：将 `policy-diff-comparison/` 或 `photo-to-isometric-poster/` 目录放入 `~/.qwenworkcn/skills/`，或在聊天中让助手直接使用该技能。
