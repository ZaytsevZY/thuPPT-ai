# PPT Remaker

基于清华风格模板的 PPT 自动生成工具。输入文字大纲，通过大模型（Kimi K2.5）生成结构化内容，自动匹配模板页面并输出新 PPT。

## 快速开始

### 1. 安装依赖

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

### 2. 设置 API Key

```bash
export MOONSHOT_API_KEY='your-moonshot-api-key'
```

API Key 在 [Kimi 开放平台](https://platform.moonshot.cn/) 获取。

### 3. 放置模板文件

将 `ppt参考模板.pptx` 复制到项目根目录（该文件在 `.gitignore` 中，需要手动获取）。

### 4. 运行

```bash
cd src
python agent.py
```

按提示输入主题或大纲，Agent 会生成大纲供你确认修改，确认后自动输出 PPT。

## 项目结构

```
ppt_remaker/
├── ppt参考模板.pptx                  # 模板源文件
├── template/
│   └── schema.json                   # 模板结构化描述（自动生成）
├── src/
│   ├── analyzer.py                   # 模板解析器（python-pptx）
│   ├── generator.py                  # PPT 生成器（OOXML 操作）
│   ├── llm_client.py                 # Kimi K2.5 API 客户端
│   └── agent.py                      # 主程序：交互式生成
├── output/                           # 生成的 PPT 输出
└── requirements.txt
```

### 解析模板（可选）

如果需要重新解析模板（例如换了模板文件）：

```bash
cd src
python analyzer.py
```

输出到 `template/schema.json`。

## 工作原理

```text
用户输入大纲
  ↓
Kimi K2.5 生成结构化大纲（JSON）
  ↓
用户交互确认/修改大纲
  ↓
匹配模板页面 + 绑定内容到 slot
  ↓
OOXML 复制模板页 → 替换文本 → 输出 .pptx
```

核心原则：**不让大模型决定坐标和样式**。所有视觉属性（字体、颜色、位置、装饰元素）从模板原样继承，大模型只负责内容。

## 技术栈

| 功能 | 技术 |
|------|------|
| 模板解析 | python-pptx |
| PPT 生成 | OOXML 直接操作（zipfile + lxml） |
| 大模型 | Kimi K2.5（兼容 OpenAI SDK） |
| 交互方式 | 终端对话 |
