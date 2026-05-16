"""
PPT 生成器：基于 OOXML 直接操作，复制模板页并替换内容。
核心原则：复制整页 XML → 只替换文本/图片 → 保留所有样式和装饰
"""
import copy
import json
import os
import re
import shutil
import tempfile
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}

NSMAP = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


def _find_elements_by_name(slide_xml, target_names):
    """根据 shape name 查找 XML 元素，返回 {name: element}"""
    root = etree.fromstring(slide_xml)
    results = {}
    for sp in root.xpath(".//p:cSld/p:spTree/*", namespaces=NS):
        cNvPr_list = sp.xpath(".//p:nvSpPr/p:cNvPr | .//p:nvGrpSpPr/p:cNvPr | .//p:nvPicPr/p:cNvPr", namespaces=NS)
        if not cNvPr_list:
            cNvPr_list = sp.xpath(".//p:cNvPr", namespaces=NS)
        if cNvPr_list:
            name = cNvPr_list[0].get("name", "")
            if name in target_names:
                results[name] = sp
    return results


def _replace_text_in_element(element, new_text):
    """替换元素中所有 <a:t> 的文本，保留 run 样式"""
    a_t_elements = element.xpath(".//a:t", namespaces=NS)
    if not a_t_elements:
        return

    # 策略：把所有文本放入第一个 a:t，清空其余
    if len(a_t_elements) == 1:
        a_t_elements[0].text = new_text
    else:
        a_t_elements[0].text = new_text
        for a_t in a_t_elements[1:]:
            # 清空而不是删除，保持 XML 结构完整
            a_t.text = ""
            # 同时清空同一 run 中的其他格式化标记


def _get_slide_files(zf):
    """获取 zip 中所有 slide 文件列表，按序号排序"""
    files = []
    for name in zf.namelist():
        m = re.match(r"ppt/slides/slide(\d+)\.xml$", name)
        if m:
            files.append((int(m.group(1)), name))
    files.sort()
    return files


def _get_slide_rels_path(slide_path):
    """从 slide 路径推导 relationships 文件路径"""
    return slide_path.replace("ppt/slides/", "ppt/slides/_rels/") + ".rels"


def _renumber_slides(content_types_xml, slide_entries):
    """更新 [Content_Types].xml 中的 slide 引用"""
    root = etree.fromstring(content_types_xml)
    ns = "http://schemas.openxmlformats.org/package/2006/content-types"

    # 移除旧 slide 条目
    for override in root.findall(f"{{{ns}}}Override"):
        part = override.get("PartName", "")
        if re.match(r"/ppt/slides/slide\d+\.xml", part):
            root.remove(override)

    # 添加新条目
    for idx in range(1, len(slide_entries) + 1):
        override = etree.SubElement(root, f"{{{ns}}}Override")
        override.set("PartName", f"/ppt/slides/slide{idx}.xml")
        override.set("ContentType", "application/vnd.openxmlformats-officedocument.presentationml.slide+xml")

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _update_presentation_xml(prs_xml, slide_count):
    """更新 presentation.xml 中的 slide 引用列表"""
    root = etree.fromstring(prs_xml)

    # 找到 sldIdLst
    sldIdLst = root.xpath(".//p:sldIdLst", namespaces=NS)
    if not sldIdLst:
        return prs_xml
    sldIdLst = sldIdLst[0]

    # 清除旧条目
    for child in list(sldIdLst):
        sldIdLst.remove(child)

    # 添加新条目
    for i in range(1, slide_count + 1):
        sldId = etree.SubElement(sldIdLst, f"{{{NS['p']}}}sldId")
        sldId.set("id", str(256 + i))
        sldId.set(f"{{{NS['r']}}}id", f"rId{i}")

    # 更新 relationships
    # （需要在 presentation.xml.rels 中添加对应关系）

    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


class PPTGenerator:
    """
    从模板 PPT 复制指定页面，替换文本/图片后输出新 PPT。
    """

    def __init__(self, template_path):
        self.template_path = template_path
        self.template_dir = os.path.dirname(template_path)

    def generate(self, page_plans, output_path):
        """
        page_plans: [
            {
                "source_slide_index": 1,   # 模板中第几页（1-based）
                "replacements": {
                    "文本框 7": "新标题",     # shape name → 新文本
                    "矩形 9": "新内容",
                }
            },
            ...
        ]
        """
        with ZipFile(self.template_path, "r") as zf:
            all_files = zf.namelist()
            all_content = {}
            for f in all_files:
                all_content[f] = zf.read(f)

        source_indices = [p["source_slide_index"] for p in page_plans]

        new_files = {}
        new_slide_entries = []

        # 只保留必要的基础文件，排除所有 slide、notesSlide、多余 media
        for path, data in all_content.items():
            # 排除所有 slide XML 和 rels（后面按需添加）
            if re.match(r"ppt/slides/", path):
                continue
            # 排除所有 notesSlide（演讲者备注）
            if re.match(r"ppt/notesSlides/", path):
                continue
            new_files[path] = data

        # 处理每个 page plan
        for new_idx, plan in enumerate(page_plans, start=1):
            source_idx = plan["source_slide_index"]
            source_slide_path = f"ppt/slides/slide{source_idx}.xml"
            source_rels_path = _get_slide_rels_path(source_slide_path)

            # 读取源 slide XML
            slide_xml = all_content.get(source_slide_path)
            if slide_xml is None:
                raise FileNotFoundError(f"模板中未找到 slide{source_idx}: {source_slide_path}")

            # 替换文本
            if plan.get("replacements"):
                root = etree.fromstring(slide_xml)
                replacements = plan["replacements"]

                for sp in root.xpath(".//p:cSld/p:spTree/*", namespaces=NS):
                    # 获取 shape name
                    cNvPr_list = sp.xpath(".//p:cNvPr", namespaces=NS)
                    if not cNvPr_list:
                        continue
                    name = cNvPr_list[0].get("name", "")

                    if name in replacements:
                        _replace_text_in_element(sp, replacements[name])

                slide_xml = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

            # 写入新路径
            new_slide_path = f"ppt/slides/slide{new_idx}.xml"
            new_files[new_slide_path] = slide_xml
            new_slide_entries.append((new_idx, new_slide_path))

            # 复制关系文件（路径映射）
            if source_rels_path in all_content:
                new_rels_path = _get_slide_rels_path(new_slide_path)
                new_files[new_rels_path] = all_content[source_rels_path]

            # 复制引用的 media 文件（确保存在）
            if source_rels_path in all_content:
                rels_root = etree.fromstring(all_content[source_rels_path])
                for rel in rels_root:
                    target = rel.get("Target", "")
                    if target.startswith("../"):
                        media_path = "ppt/" + target.replace("../", "")
                    elif target.startswith("/"):
                        media_path = target.lstrip("/")
                    else:
                        media_path = f"ppt/slides/{target}"

                    if media_path in all_content and media_path not in new_files:
                        new_files[media_path] = all_content[media_path]

        # 先算出 slide 用的 rId（避免和已有关系冲突）
        prs_rels_path = "ppt/_rels/presentation.xml.rels"
        max_rid = 0
        if prs_rels_path in all_content:
            rels_root_tmp = etree.fromstring(all_content[prs_rels_path])
            for rel in rels_root_tmp:
                rid = rel.get("Id", "")
                if rid.startswith("rId"):
                    try:
                        max_rid = max(max_rid, int(rid[3:]))
                    except ValueError:
                        pass

        slide_rids = [f"rId{max_rid + i + 1}" for i in range(len(new_slide_entries))]

        # 更新 presentation.xml 中的 slide 列表
        prs_xml = all_content.get("ppt/presentation.xml")
        if prs_xml:
            prs_root = etree.fromstring(prs_xml)

            # 更新 sldIdLst
            sldIdLst = prs_root.xpath(".//p:sldIdLst", namespaces=NS)
            if sldIdLst:
                sldIdLst = sldIdLst[0]
                for child in list(sldIdLst):
                    sldIdLst.remove(child)
                for i in range(len(new_slide_entries)):
                    sldId = etree.SubElement(sldIdLst, f"{{{NS['p']}}}sldId")
                    sldId.set("id", str(256 + i + 1))
                    sldId.set(f"{{{NS['r']}}}id", slide_rids[i])

            new_files["ppt/presentation.xml"] = etree.tostring(
                prs_root, xml_declaration=True, encoding="UTF-8", standalone=True
            )

        # 更新 presentation.xml.rels
        if prs_rels_path in all_content:
            rels_root = etree.fromstring(all_content[prs_rels_path])
            rels_ns = "http://schemas.openxmlformats.org/package/2006/relationships"

            # 移除旧 slide 关系
            for rel in list(rels_root):
                target = rel.get("Target", "")
                if re.match(r"slides/slide\d+\.xml$", target):
                    rels_root.remove(rel)

            # 添加新关系
            for i in range(len(new_slide_entries)):
                rel = etree.SubElement(rels_root, f"{{{rels_ns}}}Relationship")
                rel.set("Id", slide_rids[i])
                rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide")
                rel.set("Target", f"slides/slide{i + 1}.xml")

            new_files[prs_rels_path] = etree.tostring(
                rels_root, xml_declaration=True, encoding="UTF-8", standalone=True
            )

        # 更新 [Content_Types].xml
        ct_path = "[Content_Types].xml"
        if ct_path in all_content:
            new_files[ct_path] = _renumber_slides(all_content[ct_path], new_slide_entries)

        # 清理未使用的 media 文件：只保留被 slide rels 引用的
        referenced_media = set()
        for path, data in new_files.items():
            if path.startswith("ppt/slides/_rels/"):
                try:
                    rels_root = etree.fromstring(data)
                    for rel in rels_root:
                        target = rel.get("Target", "")
                        if target.startswith("../"):
                            referenced_media.add("ppt/" + target.replace("../", ""))
                        elif not target.startswith("/"):
                            referenced_media.add(f"ppt/slides/{target}")
                except Exception:
                    pass
        for path in list(new_files.keys()):
            if path.startswith("ppt/media/") and path not in referenced_media:
                del new_files[path]

        # 写入输出文件
        os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
        with ZipFile(output_path, "w", ZIP_DEFLATED) as zf_out:
            for path, data in sorted(new_files.items()):
                zf_out.writestr(path, data)

        return output_path


def main():
    """测试：从模板中复制封面+一个内容页，替换文字"""
    import sys

    base_dir = os.path.dirname(os.path.dirname(__file__))
    template_path = os.path.join(base_dir, "ppt参考（完整ppt，非模板）.pptx")
    output_path = os.path.join(base_dir, "output", "test_output.pptx")

    # 先读取 schema 找到各页的 shape 名称
    schema_path = os.path.join(base_dir, "template", "schema.json")
    with open(schema_path) as f:
        schema = json.load(f)

    # 封面页（slide 1）
    cover_shapes = {}
    for e in schema["slides"][0]["elements"]:
        if e["text"] and e["text"].strip():
            cover_shapes[e["name"]] = e["text"]

    # 内容页（slide 3）
    content_shapes = {}
    for e in schema["slides"][2]["elements"]:
        if e["text"] and e["text"].strip():
            content_shapes[e["name"]] = e["text"]

    print("封面页文本元素:")
    for name, text in cover_shapes.items():
        print(f"  {name}: {text[:50]}")
    print()
    print("内容页文本元素:")
    for name, text in content_shapes.items():
        print(f"  {name}: {text[:50]}")

    # 生成测试 PPT
    page_plans = [
        {
            "source_slide_index": 1,
            "replacements": {
                "文本框 7": "测试标题：PPT自动生成测试",
                "文本框 2": "张三 | 2026年5月",
            },
        },
        {
            "source_slide_index": 3,
            "replacements": {
                "标题 1": "这是一个自动生成的标题",
                "矩形 9": "这是替换后的第一段正文内容，用来测试文本替换功能是否正常工作。",
                "矩形 10": "这是替换后的第二段正文内容，保留原有样式和布局。",
                "矩形 2": "这是第三段内容。",
                "矩形 3": "这是第四段内容，测试多文本框替换。",
            },
        },
    ]

    gen = PPTGenerator(template_path)
    gen.generate(page_plans, output_path)
    print(f"\n测试 PPT 已生成: {output_path}")


if __name__ == "__main__":
    main()
