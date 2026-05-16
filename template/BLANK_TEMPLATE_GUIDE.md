# 空白模板制作指南

## 需要多少页

从 35 页模板中分析后，建议制作 **10 页**，覆盖最常用的布局：

| 序号 | 页面类型 | 参考源页 | 说明 |
|------|----------|----------|------|
| 1 | cover | Slide 1 | 封面：标题 + 作者/日期 + 校徽 |
| 2 | toc | Slide 2 | 目录：4 项目录条目 |
| 3 | section | Slide 3 或 6 | 章节过渡页：大标题 + 装饰色块 |
| 4 | content_4text | Slide 3 | 标题 + 4 个正文文本框 + 右侧图片 |
| 5 | content_2col | Slide 5 | 标题 + 左右两栏（问/答式） |
| 6 | content_quote | Slide 6 | 标题 + 左侧图片 + 右侧正文 + 引言标签 |
| 7 | content_image | Slide 8 | 标题 + 多图多文混排（人物卡片式） |
| 8 | content_cards | Slide 11 | 标题 + 2-3 个并排卡片（图+文） |
| 9 | chart | Slide 17 或 20 | 数据图表页 |
| 10 | ending | Slide 35 | 结束页 |

如果后面需要更多变体（时间轴、表格页等），可以随时加。

## 每页要做什么

### 精度要求

- **保留所有装饰元素**：背景色块、线条、渐变、图标、装饰性矩形 — 这些一个都不要删
- **保留所有图片框**：即使是占位图片也保留，程序后面可以替换图片内容
- **清空文本内容**：把可替换的文本框文字清空，但**不要删文本框本身**
- **不要改任何位置和尺寸**：x, y, w, h 一律不动
- **不要改任何样式**：字体、字号、颜色、加粗、对齐方式 一律不动

### 命名规范

在 PowerPoint 的「开始 → 选择 → 选择窗格」中，把每个元素重命名。

#### 文本类 slot（可替换内容）

```
slot.title          页面主标题
slot.subtitle       副标题
slot.body.1         第 1 段正文
slot.body.2         第 2 段正文
slot.body.3         第 3 段正文
slot.body.4         第 4 段正文
slot.author         作者/日期
slot.quote          引言文字
slot.quote.source   引言出处
slot.caption.1      图片说明文字 1
slot.caption.2      图片说明文字 2
```

#### 图片类 slot

```
slot.image.main     主图片
slot.image.1        图片 1
slot.image.2        图片 2
slot.image.3        图片 3
```

#### 目录专用

```
slot.toc.title      目录标题（"目 录"）
slot.toc.1          第 1 条目录
slot.toc.2          第 2 条目录
slot.toc.3          第 3 条目录
slot.toc.4          第 4 条目录
```

#### 不可替换的装饰（加 locked 前缀）

```
locked.bg           背景图/背景色块
locked.deco.1       装饰元素 1（线条、色条等）
locked.deco.2       装饰元素 2
locked.logo         校徽 logo
```

**原则**：`slot.*` 的替换文字，`locked.*` 的永远不动。

## 逐页命名示例

### 第 1 页：cover（参考 Slide 1）

```
线条        → locked.deco.line
图片 1      → locked.logo
文本框 2     → slot.author       （清空，留空文本框）
文本框 7     → slot.title        （清空，留空文本框）
```

### 第 2 页：toc（参考 Slide 2）

```
图片 11        → locked.logo.small
timg-1-03.jpg  → locked.bg
矩形           → locked.deco.bar
文本框 7        → slot.toc.title    （保留"目 录"或清空）
组合 13        → slot.toc.1        （组合内文字清空）
组合 16        → slot.toc.2
组合 22        → slot.toc.3
组合 25        → slot.toc.4
```

### 第 3 页：content_4text（参考 Slide 3）

```
标题 1   → slot.title       （清空）
矩形 9   → slot.body.1      （清空）
矩形 10  → slot.body.2      （清空）
矩形 2   → slot.body.3      （清空）
矩形 3   → slot.body.4      （清空）
图片 4   → slot.image.main   （保留占位图）
```

### 第 4 页：content_2col（参考 Slide 5）

```
标题 1   → slot.title
矩形 9（第1个）→ slot.body.1      （"德智体美劳..."那段）
矩形 6          → slot.subtitle.1  （"培养什么人"标签）
矩形 9（第2个）→ slot.body.2
矩形 15         → slot.subtitle.2  （"为谁培养人"标签）
矩形 9（第3个）→ slot.body.3
矩形 7          → slot.subtitle.3  （"如何培养人"标签）
矩形 12         → locked.deco.1
```

注意：Slide 5 有多个同名「矩形 9」，在 PowerPoint 选择窗格中逐个改名即可区分。

## 注释写在哪里

不用写在 PPT 里。写在 `template/page_types.json` 中，这是给程序和人看的。

格式如下：

```json
[
  {
    "page_index": 1,
    "page_type": "cover",
    "description": "封面页：左侧校徽，中下标题+作者日期",
    "source_slide": 1,
    "slots": {
      "slot.title": {
        "role": "主标题",
        "max_chars": 30,
        "example": "2025年新上岗班主任、辅导员培训开班报告"
      },
      "slot.author": {
        "role": "作者和日期",
        "max_chars": 20,
        "example": "白本锋\n2025年8月13日",
        "note": "用换行分隔姓名和日期"
      }
    }
  },
  {
    "page_index": 2,
    "page_type": "toc",
    "description": "目录页：4个条目，紫色渐变背景",
    "source_slide": 2,
    "slots": {
      "slot.toc.title": {
        "role": "目录标题",
        "max_chars": 6,
        "example": "目 录",
        "note": "通常固定不变"
      },
      "slot.toc.1": {
        "role": "目录第1条",
        "max_chars": 15,
        "example": "坚持把立德树人作为根本任务"
      },
      "slot.toc.2": { "role": "目录第2条", "max_chars": 15 },
      "slot.toc.3": { "role": "目录第3条", "max_chars": 15 },
      "slot.toc.4": { "role": "目录第4条", "max_chars": 15 }
    }
  },
  {
    "page_index": 3,
    "page_type": "content_4text",
    "description": "内容页：标题 + 4个正文文本框 + 右侧装饰图",
    "source_slide": 3,
    "slots": {
      "slot.title": {
        "role": "页面标题",
        "max_chars": 20,
        "example": "坚持把立德树人作为根本任务"
      },
      "slot.body.1": {
        "role": "正文第1段（最大，宽度12.3英寸）",
        "max_chars": 80,
        "example": "要把立德树人的成效作为检验学校一切工作的根本标准。"
      },
      "slot.body.2": { "role": "正文第2段", "max_chars": 120 },
      "slot.body.3": { "role": "正文第3段（宽9.7英寸，较短）", "max_chars": 80 },
      "slot.body.4": { "role": "正文第4段", "max_chars": 100 }
    }
  }
]
```

### max_chars 怎么估算

根据元素宽度（英寸）和字号（pt）估算：
- 标题（28-36pt, 10英寸宽）：约 **15-20** 中文字符
- 正文（14-18pt, 12英寸宽）：约 **80-120** 中文字符
- 正文（14-18pt, 6英寸宽）：约 **40-60** 中文字符
- 小标签（12pt, 4英寸宽）：约 **15** 中文字符

规则：**1 个中文字符 ≈ 字号(pt) × 1.33 EMU**，元素宽度（英寸）× 914400 = 宽度(EMU)，字符数 ≈ 宽度EMU / (字号 × 12700) × 0.85（留边距）

## 操作步骤

1. 复制 `ppt参考（完整ppt，非模板）.pptx` 为 `template_blank.pptx`
2. 在 PowerPoint 中打开 `template_blank.pptx`
3. 删除不需要的页面，只留上面列的 10 页
4. 在每页上：打开「选择窗格」，按命名规范重命名每个元素
5. 清空所有 `slot.*` 元素的文字（选中文字 → Delete，不要删文本框）
6. 保存
7. 把 `page_types.json` 填好（可以先用上面的示例，后续逐页补充）
8. 告诉我，我来更新解析器和生成器读取命名
