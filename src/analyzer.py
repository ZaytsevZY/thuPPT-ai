"""
模板解析器：用 python-pptx 读取模板 PPT，生成结构化 schema.json
"""
import json
import sys
import os
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Emu


def emu_to_inches(v):
    return round(v / 914400, 4) if v else None


def analyze_shape(shape, z_index):
    item = {
        "z_index": z_index,
        "shape_id": shape.shape_id,
        "name": shape.name,
        "type": str(shape.shape_type),
        "x_emu": int(shape.left),
        "y_emu": int(shape.top),
        "w_emu": int(shape.width),
        "h_emu": int(shape.height),
        "x_in": emu_to_inches(shape.left),
        "y_in": emu_to_inches(shape.top),
        "w_in": emu_to_inches(shape.width),
        "h_in": emu_to_inches(shape.height),
        "rotation": getattr(shape, "rotation", 0),
        "has_text_frame": shape.has_text_frame,
        "text": None,
        "runs": None,
        "is_image": False,
        "is_table": False,
        "is_chart": False,
        "is_placeholder": False,
        "is_group": False,
    }

    if shape.has_text_frame:
        item["text"] = shape.text
        runs = []
        for p in shape.text_frame.paragraphs:
            for r in p.runs:
                color_str = None
                try:
                    if r.font.color and r.font.color.type is not None:
                        color_val = r.font.color.rgb
                        if color_val:
                            color_str = str(color_val)
                except Exception:
                    pass
                runs.append({
                    "text": r.text,
                    "font_name": r.font.name,
                    "font_size_pt": round(r.font.size.pt, 1) if r.font.size else None,
                    "bold": r.font.bold,
                    "italic": r.font.italic,
                    "color": color_str,
                })
        item["runs"] = runs

    if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
        item["is_image"] = True
        try:
            item["image_content_type"] = shape.image.content_type
        except Exception:
            pass

    if shape.has_table:
        item["is_table"] = True
        item["table"] = {
            "rows": len(shape.table.rows),
            "cols": len(shape.table.columns),
        }

    if shape.has_chart:
        item["is_chart"] = True
        item["chart_type"] = str(shape.chart.chart_type)

    if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
        item["is_group"] = True

    if shape.is_placeholder:
        item["is_placeholder"] = True
        item["placeholder_idx"] = shape.placeholder_format.idx
        item["placeholder_type"] = str(shape.placeholder_format.type)

    return item


def guess_page_type(slide_info):
    """根据元素特征猜测页面类型"""
    elements = slide_info["elements"]
    texts = [e["text"] for e in elements if e["text"] and e["text"].strip()]
    has_image = any(e["is_image"] for e in elements)
    has_chart = any(e["is_chart"] for e in elements)
    has_table = any(e["is_table"] for e in elements)
    shape_count = len(elements)

    joined = " ".join(texts)

    # 封面：通常在第一页，文字少
    if slide_info["index"] == 1 and shape_count <= 8:
        return "cover"

    # 目录页：包含"目录"或"目 录"
    if any("目录" in t or "目 录" in t for t in texts):
        return "toc"

    # 结束页：通常在最后
    if "谢谢" in joined or "thank" in joined.lower():
        return "ending"

    # 图表页
    if has_chart:
        return "chart"

    # 表格页
    if has_table:
        return "table"

    # 图片内容页
    if has_image and shape_count > 10:
        return "image_content"

    # 多元素内容页（卡片/多栏）
    if shape_count > 20:
        return "multi_column"

    # 普通内容页
    return "content"


def analyze_template(pptx_path):
    prs = Presentation(pptx_path)

    schema = {
        "source": os.path.basename(pptx_path),
        "slide_width_emu": prs.slide_width,
        "slide_height_emu": prs.slide_height,
        "slide_width_in": emu_to_inches(prs.slide_width),
        "slide_height_in": emu_to_inches(prs.slide_height),
        "slide_count": len(prs.slides),
        "layouts": [],
        "slides": [],
    }

    # 解析 layouts
    for i, layout in enumerate(prs.slide_layouts):
        layout_info = {
            "index": i,
            "name": layout.name,
            "placeholder_count": len(layout.placeholders),
            "placeholders": [],
        }
        for ph in layout.placeholders:
            layout_info["placeholders"].append({
                "idx": ph.placeholder_format.idx,
                "type": str(ph.placeholder_format.type),
                "name": ph.name,
            })
        schema["layouts"].append(layout_info)

    # 解析每页 slide
    for i, slide in enumerate(prs.slides):
        slide_info = {
            "index": i + 1,
            "layout_name": slide.slide_layout.name,
            "element_count": len(slide.shapes),
            "elements": [],
        }

        for z, shape in enumerate(slide.shapes):
            item = analyze_shape(shape, z)
            slide_info["elements"].append(item)

        slide_info["page_type_guess"] = guess_page_type(slide_info)
        schema["slides"].append(slide_info)

    return schema


def main():
    if len(sys.argv) < 2:
        pptx_path = os.path.join(
            os.path.dirname(os.path.dirname(__file__)),
            "ppt参考（完整ppt，非模板）.pptx"
        )
    else:
        pptx_path = sys.argv[1]

    output_dir = os.path.join(os.path.dirname(os.path.dirname(__file__)), "template")
    os.makedirs(output_dir, exist_ok=True)
    output_path = os.path.join(output_dir, "schema.json")

    print(f"正在解析: {pptx_path}")
    schema = analyze_template(pptx_path)

    with open(output_path, "w", encoding="utf-8") as f:
        json.dump(schema, f, ensure_ascii=False, indent=2)

    # 打印摘要
    print(f"\n共 {schema['slide_count']} 页，{len(schema['layouts'])} 种 layout")
    print(f"画布: {schema['slide_width_in']}\" × {schema['slide_height_in']}\"")
    print()

    from collections import Counter
    type_counts = Counter(s["page_type_guess"] for s in schema["slides"])
    print("页面类型分布:")
    for ptype, count in type_counts.most_common():
        pages = [s["index"] for s in schema["slides"] if s["page_type_guess"] == ptype]
        print(f"  {ptype}: {count} 页 → {pages}")

    print(f"\n已保存到: {output_path}")


if __name__ == "__main__":
    main()
