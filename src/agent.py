"""
PPT 生成 Agent：交互式大纲生成 + 自动 PPT 输出
"""
import json
import os
import sys
import time

from analyzer import analyze_template
from generator import PPTGenerator
from llm_client import LLMClient


BASE_DIR = os.path.dirname(os.path.dirname(__file__))
TEMPLATE_PPTX = os.path.join(BASE_DIR, "ppt参考模板.pptx")
SCHEMA_PATH = os.path.join(BASE_DIR, "template", "schema.json")
OUTPUT_DIR = os.path.join(BASE_DIR, "output")


def load_schema():
    if not os.path.exists(SCHEMA_PATH):
        print("schema.json 不存在，正在从模板解析...")
        schema = analyze_template(TEMPLATE_PPTX)
        with open(SCHEMA_PATH, "w", encoding="utf-8") as f:
            json.dump(schema, f, ensure_ascii=False, indent=2)
        return schema
    with open(SCHEMA_PATH, encoding="utf-8") as f:
        return json.load(f)


def get_page_type_map(schema):
    """从 schema 中提取每种 page_type 的代表性页面"""
    type_map = {}
    for slide in schema["slides"]:
        pt = slide["page_type_guess"]
        if pt not in type_map:
            type_map[pt] = []
        type_map[pt].append(slide["index"])
    return type_map


def build_template_pages_info(schema):
    """构建供 LLM 版式选择用的页面摘要"""
    pages = []
    for slide in schema["slides"]:
        elements_summary = []
        for e in slide["elements"]:
            info = {"name": e["name"], "type": e["type"]}
            if e["text"] and e["text"].strip():
                info["text_preview"] = e["text"][:40]
            if e["is_image"]:
                info["has_image"] = True
            if e["is_chart"]:
                info["has_chart"] = True
            if e["is_table"]:
                info["has_table"] = True
            elements_summary.append(info)

        pages.append({
            "index": slide["index"],
            "page_type": slide["page_type_guess"],
            "layout": slide["layout_name"],
            "element_count": slide["element_count"],
            "elements": elements_summary,
        })
    return pages


def print_outline(outline):
    """格式化打印大纲"""
    print(f"\n  标题: {outline.get('title', '')}")
    if outline.get("subtitle"):
        print(f"  副标题: {outline['subtitle']}")
    if outline.get("author"):
        print(f"  作者: {outline['author']}")
    print(f"  共 {len(outline.get('slides', []))} 页")
    print("  " + "-" * 50)

    for i, slide in enumerate(outline.get("slides", []), 1):
        pt = slide.get("page_type", "unknown")
        title = slide.get("title", "")
        if pt == "cover":
            print(f"  [{i:2d}] [{pt:12s}] {slide.get('title', '')} / {slide.get('subtitle', '')}")
        elif pt == "toc":
            items = slide.get("items", [])
            print(f"  [{i:2d}] [{pt:12s}] 目录: {', '.join(items[:5])}")
        elif pt == "ending":
            print(f"  [{i:2d}] [{pt:12s}] {slide.get('text', '')[:40]}")
        else:
            body = slide.get("body", [])
            body_preview = f" ({len(body)} 个要点)" if body else ""
            print(f"  [{i:2d}] [{pt:12s}] {title}{body_preview}")


PAGE_TYPES_PATH = os.path.join(BASE_DIR, "template", "page_types.json")


def load_page_types():
    """加载页面类型定义（含 slot 映射）"""
    if not os.path.exists(PAGE_TYPES_PATH):
        return []
    with open(PAGE_TYPES_PATH, encoding="utf-8") as f:
        return json.load(f)


def match_slide_to_template(slide_content, page_types):
    """
    根据 page_type 从 page_types.json 中找到匹配的模板页。
    返回 page_type 配置，或 None。
    """
    page_type = slide_content.get("page_type", "content")

    for pt in page_types:
        if pt["page_type"] == page_type:
            return pt
        # 兼容：content_4text 等也能匹配 content
        if pt["page_type"].startswith("content") and page_type == "content":
            return pt

    return None


def generate_replacements(slide_content, page_type_config, template_slide):
    """
    根据 page_types.json 中的 slot 定义 + LLM 输出的内容，
    生成 {shape_name: new_text} 的替换映射。
    """
    replacements = {}

    if not page_type_config:
        return replacements

    page_type = slide_content.get("page_type", "content")
    slot_defs = page_type_config.get("slots", {})

    if page_type == "cover":
        if "slot.title" in slot_defs:
            replacements["slot.title"] = slide_content.get("title", "")
        if "slot.author+date" in slot_defs:
            author = slide_content.get("author", "")
            date = slide_content.get("date", "")
            replacements["slot.author+date"] = f"{author} | {date}" if author else ""

    elif page_type == "toc":
        items = slide_content.get("items", [])
        num_labels = ["一", "二", "三", "四", "五", "六", "七", "八"]
        # 正文 slot: slot.目录1, slot.目录2, ...
        toc_text_slots = [k for k in slot_defs if k.startswith("slot.目录") and "序号" not in k]
        toc_text_slots.sort(key=lambda k: k)
        for i, slot_name in enumerate(toc_text_slots):
            if i < len(items):
                replacements[slot_name] = items[i]
        # 序号 slot: slot.目录序号1, slot.目录序号2, ...
        toc_num_slots = [k for k in slot_defs if "序号" in k]
        toc_num_slots.sort(key=lambda k: k)
        for i, slot_name in enumerate(toc_num_slots):
            if i < len(num_labels):
                replacements[slot_name] = num_labels[i]

    elif page_type == "ending":
        pass  # 结束页不需要替换

    else:
        # 通用内容页匹配
        title = slide_content.get("title", "")
        body_items = slide_content.get("body", [])
        body_idx = 0

        for slot_name in slot_defs:
            role = slot_defs[slot_name].get("role", "")
            if "标题" in role and "副" not in role and "子" not in role and "标签" not in role:
                replacements[slot_name] = title
            elif "副标题" in role or "总结" in role:
                replacements[slot_name] = slide_content.get("subtitle", "")
            elif "正文" in role or "要点" in role:
                if body_idx < len(body_items):
                    replacements[slot_name] = body_items[body_idx]
                    body_idx += 1

    return replacements


def run():
    print("=" * 60)
    print("  PPT 自动生成 Agent（清华模板）")
    print("  使用 Kimi K2.5 生成内容，基于模板页复制+替换")
    print("=" * 60)

    # 加载模板 schema 和页面类型
    schema = load_schema()
    page_types = load_page_types()
    print(f"\n已加载模板: {schema['slide_count']} 页, {len(page_types)} 种样板页")
    for pt in page_types:
        print(f"  模板页 {pt['source_slide']:2d}: [{pt['page_type']:20s}] {pt['description']}")

    # 解析命令行参数
    verbose = "--verbose" in sys.argv or "-v" in sys.argv

    # 初始化 LLM
    try:
        llm = LLMClient(verbose=verbose)
    except ValueError as e:
        print(f"\n错误: {e}")
        print("请运行: export MOONSHOT_API_KEY='your-api-key'")
        return

    # 检查 API 连通性
    print("\n正在检查 API 连通性...")
    if not llm.check_connection():
        print("API 不可用，请检查 Key 和网络后重试。")
        return

    # 交互：获取用户输入
    print("\n" + "=" * 60)
    print("请输入 PPT 的主题或大纲（输入空行结束，需要两次enter）：")
    print("=" * 60)

    lines = []
    while True:
        try:
            line = input()
        except EOFError:
            break
        if line.strip() == "" and lines:
            break
        if line.strip():
            lines.append(line.strip())

    if not lines:
        print("未输入内容，退出。")
        return

    user_input = "\n".join(lines)

    # 阶段 1：生成大纲
    print("\n正在调用 Kimi K2.5 生成大纲（一句话的提示词约耗时2-5分钟）...")
    outline = llm.generate_outline(user_input, page_types)

    print("\n生成的大纲如下：")
    print_outline(outline)

    # 交互修改循环
    while True:
        print("\n" + "-" * 60)
        print("请输入修改意见（直接回车确认生成，输入 'q' 退出）：")
        feedback = input("> ").strip()

        if feedback.lower() == "q":
            print("已退出。")
            return

        if not feedback:
            break

        print("正在修改大纲...")
        outline = llm.refine_outline(outline, feedback, page_types)
        print("\n修改后的大纲：")
        print_outline(outline)

    # 阶段 2：匹配模板页 + 生成替换映射
    print("\n正在匹配模板页并生成替换映射...")

    page_plans = []
    for slide in outline.get("slides", []):
        pt_config = match_slide_to_template(slide, page_types)
        if pt_config:
            template_index = pt_config["source_slide"]
            template_slide = schema["slides"][template_index - 1]
            replacements = generate_replacements(slide, pt_config, template_slide)
        else:
            # fallback：用第 3 页作为默认内容页
            template_index = 3
            template_slide = schema["slides"][2]
            replacements = {}
            if slide.get("title"):
                replacements["slot.title"] = slide["title"]
            body = slide.get("body", [])
            for i, e in enumerate(template_slide["elements"]):
                if e["name"].startswith("slot.text") and i < len(body):
                    replacements[e["name"]] = body[i]

        page_plans.append({
            "source_slide_index": template_index,
            "replacements": replacements,
        })

        pt = slide.get("page_type", "")
        title = slide.get("title", "")[:30]
        slot_count = len([k for k in replacements if k.startswith("slot.")])
        print(f"  页面 {len(page_plans):2d}: [{pt:12s}] {title:30s} ← 模板页 {template_index} ({slot_count} slots)")

    # 阶段 3：生成 PPT
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    timestamp = time.strftime("%Y%m%d_%H%M%S")
    output_path = os.path.join(OUTPUT_DIR, f"output_{timestamp}.pptx")

    print(f"\n正在生成 PPT: {output_path}")
    gen = PPTGenerator(TEMPLATE_PPTX)
    gen.generate(page_plans, output_path)

    print(f"\n生成完成！文件: {output_path}")
    print("请用 PowerPoint 或 WPS 打开查看效果。")


if __name__ == "__main__":
    run()
