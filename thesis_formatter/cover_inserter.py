"""封面页插入：从模板提取指定页，插入到论文初稿开头（含图片重绑定）"""

from __future__ import annotations

import copy
import logging
from docx import Document
from docx.oxml.ns import qn, nsmap
from docx.opc.constants import RELATIONSHIP_TYPE as RT

logger = logging.getLogger(__name__)

# VML 命名空间（python-docx 的 qn 不支持 v: 前缀）
_NS_V = "urn:schemas-microsoft-com:vml"

def _qn(tag: str) -> str:
    """扩展 qn，支持 v: 前缀（VML 命名空间）。"""
    if tag.startswith("v:"):
        return f"{{{_NS_V}}}{tag[2:]}"
    return qn(tag)


def _has_page_break(para_el) -> bool:
    """检测段落中是否有显式分页符 <w:br w:type="page"/>"""
    for br in para_el.iter(qn("w:br")):
        if br.get(qn("w:type")) == "page":
            return True
    return False


def _has_section_break(para_el) -> bool:
    """检测段落的 <w:pPr> 中是否有 <w:sectPr>"""
    pPr = para_el.find(qn("w:pPr"))
    if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
        return True
    return False


def _is_page_break_para(para_el) -> bool:
    """检测段落是否为纯分页符段落（无文字内容，只有分页符）"""
    t_elements = para_el.findall(f".//{qn('w:t')}")
    text = "".join(t.text or "" for t in t_elements).strip()
    if text:
        return False
    return _has_page_break(para_el)


def extract_pages(template_path: str, page_nums: list[int]) -> list:
    """从模板中提取指定页码的所有 body 元素（深拷贝）。

    Args:
        template_path: 模板 .docx 文件路径
        page_nums: 要提取的页码列表（1-based），如 [1, 2, 3]

    Returns:
        深拷贝的 XML 元素列表
    """
    doc = Document(template_path)
    body = doc.element.body
    children = list(body)

    # 按页分组：遍历 body 子元素，检测页边界
    pages: list[list] = [[]]  # pages[0] = 第1页的内容
    current_page = 1

    for el in children:
        tag = el.tag.split("}")[-1] if "}" in el.tag else el.tag

        if tag == "p":
            # 先把当前段落加入当前页
            pages[-1].append(el)

            # 检测页边界：分页符或分节符
            if _has_page_break(el) or _has_section_break(el):
                # 纯分页符段落属于前一页，下一段开始新页
                # 但如果段落有内容+分节符（如章标题），分节符标记本页结束
                if _has_section_break(el):
                    # 分节符：本段属于当前页，下一段开始新页
                    pages.append([])
                elif _is_page_break_para(el):
                    # 纯分页符段落：移入前一页（已经在了），下一段开始新页
                    pages.append([])
                else:
                    # 段落末尾有分页符：本段属于当前页，下一段开始新页
                    pages.append([])
        elif tag == "tbl":
            # 表格归入当前页
            pages[-1].append(el)
        elif tag == "sectPr":
            # body 级别的 sectPr（文档最后的节属性），归入当前页
            pages[-1].append(el)
        else:
            # 其他元素（如 bookmarkStart 等）归入当前页
            pages[-1].append(el)

    # 过滤空页
    pages = [p for p in pages if p]

    logger.debug("模板共 %d 页，各页元素数: %s", len(pages), [len(p) for p in pages])

    # 提取指定页的元素（深拷贝）
    result = []
    for num in page_nums:
        idx = num - 1  # 转为 0-based
        if 0 <= idx < len(pages):
            for el in pages[idx]:
                result.append(copy.deepcopy(el))
            logger.debug("已提取第 %d 页（%d 个元素）", num, len(pages[idx]))
        else:
            logger.warning("模板中不存在第 %d 页（共 %d 页）", num, len(pages))

    return result


def _rewire_images(source_doc: Document, target_doc: Document, elements: list) -> None:
    """重新绑定复制元素中的图片 relationship ID。

    查找所有 <a:blip r:embed="rIdX"/> 和 <v:imagedata r:id="rIdX"/>，
    从源文档获取图片 blob，在目标文档创建新 relationship，更新 rId。
    """
    source_part = source_doc.part
    target_part = target_doc.part

    # 收集所有需要重绑定的 rId
    rids_to_rewire: dict[str, str] = {}  # old_rid -> new_rid

    for el in elements:
        # 查找 <a:blip r:embed="rIdX"/>（嵌入图片）
        for blip in el.iter(qn("a:blip")):
            rid = blip.get(qn("r:embed"))
            if rid and rid not in rids_to_rewire:
                new_rid = _copy_relationship(source_part, target_part, rid)
                if new_rid:
                    rids_to_rewire[rid] = new_rid

        # 查找 <v:imagedata r:id="rIdX"/>（VML 图片）
        for imgdata in el.iter(_qn("v:imagedata")):
            rid = imgdata.get(qn("r:id"))
            if rid and rid not in rids_to_rewire:
                new_rid = _copy_relationship(source_part, target_part, rid)
                if new_rid:
                    rids_to_rewire[rid] = new_rid

    # 替换所有 rId 引用
    if rids_to_rewire:
        for el in elements:
            for blip in el.iter(qn("a:blip")):
                old = blip.get(qn("r:embed"))
                if old and old in rids_to_rewire:
                    blip.set(qn("r:embed"), rids_to_rewire[old])
            for imgdata in el.iter(_qn("v:imagedata")):
                old = imgdata.get(qn("r:id"))
                if old and old in rids_to_rewire:
                    imgdata.set(qn("r:id"), rids_to_rewire[old])

        logger.debug("已重绑定 %d 个图片关系", len(rids_to_rewire))


def _copy_relationship(source_part, target_part, old_rid: str) -> str | None:
    """从源文档复制一个 relationship 到目标文档，返回新的 rId。"""
    try:
        rel = source_part.rels[old_rid]
        # 获取图片数据
        image_part = rel.target_part
        # 在目标文档中创建新 relationship
        new_rid = target_part.relate_to(image_part, RT.IMAGE)
        return new_rid
    except (KeyError, Exception) as e:
        logger.warning("复制图片关系 %s 失败: %s", old_rid, e)
        return None


def insert_cover(target_doc: Document, elements: list, source_doc: Document) -> None:
    """将封面元素插入到目标文档的最前面，并在封面后添加分页符。

    Args:
        target_doc: 目标文档（论文初稿）
        elements: 从模板提取的 XML 元素列表（已深拷贝）
        source_doc: 源文档（模板），用于图片关系重绑定
    """
    if not elements:
        return

    # 重新绑定图片关系
    _rewire_images(source_doc, target_doc, elements)

    body = target_doc.element.body
    first_child = body[0] if len(body) > 0 else None

    # 在文档最前面插入封面元素（顺序插入，每次都在 first_child 之前）
    for el in elements:
        if first_child is not None:
            first_child.addprevious(el)
        else:
            body.append(el)

    # 检查最后一个封面元素是否已有分页符，避免重复插入
    last_cover = elements[-1]
    if not _has_page_break(last_cover):
        page_break_para = _make_page_break_para()
        last_cover.addnext(page_break_para)
        logger.debug("已插入 %d 个封面元素 + 分页符", len(elements))
    else:
        logger.debug("已插入 %d 个封面元素（末尾已有分页符，跳过）", len(elements))


def _make_page_break_para():  # noqa: ANN202 — returns lxml Element
    """创建一个只包含分页符的空段落。"""
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls

    p = parse_xml(
        f'<w:p {nsdecls("w")}>'
        f'<w:r><w:br w:type="page"/></w:r>'
        f'</w:p>'
    )
    return p
