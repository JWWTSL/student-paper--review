# -*- coding: utf-8 -*-
"""
add_annotations.py —— 在学生原文 docx 上添加 Word 批注，生成"老师批注版"。

老师批注版是 thesis-review skill 的核心交付：学生打开自己的论文，能直接在
每个被标记的段落看到老师的具体建议（蓝色高亮 + 右侧批注气泡）。

用法（在 SKILL.md 工作流第 7 步调用）：

    from add_annotations import add_comments_to_docx

    annotations = [
        # (段落 idx, 批注内容)
        # 段落 idx 对应 python-docx 里 doc.paragraphs[idx]
        (30,  '摘要写得不错，第一人称表达自然，技术细节也讲清楚了。'),
        (70,  '论文里图不太多，从这一章开始建议每章补 1-2 张，比如网络结构示意图或者优化前后对比图。'),
        (72,  '这张图右上角带 MMyolo 的 logo，看起来是从网上找的。建议自己用 draw.io 画一张针对你课题的版本。'),
    ]

    add_comments_to_docx(
        src='学生原文.docx',
        dst='分析报告/{学生姓名}/{学号}-{姓名}-批注版.docx',
        annotations=annotations,
        author='老师',
        initials='T',
    )

⚠️ ⚠️ ⚠️ 批注铁律（**违反就是低级错误**，详见 ../references/comment_bank.md 的"批注禁忌"章节）

【禁忌 A】绝不用 python-docx 的 `p.style.name` 判断样式问题
    学生用 WPS 写论文时，WPS 中文样式映射到 OOXML 底层 styleId 后，
    python-docx 报告的 "Heading 4" 实际是学生看到的"标题 2"——格式根本没问题！
    曾经因为这个错误，给 4 个学生写了 9 条无意义的"标题样式错误"批注。
    → 不确定就不批注样式问题

【禁忌 B】绝不出现 WPS/Word 内部术语
    ✗ "Heading 4 样式"、"标题 3 样式"、"Normal paragraph"、"List Paragraph"
    ✓ "这一行的格式跟前后不一样，选中后点工具栏'清除格式'重新设"

【禁忌 C】绝不用【XX】AI 标签前缀
    ✗ 【柔和肯定】这段写得不错
    ✗ 【建议补图】这里补一张
    ✓ 这段写得不错（或）这里建议补一张

【禁忌 D】图片问题必须真的看图
    inspect_doc 只能告诉你像素数，看不出图是不是网图。
    必须用 view 工具逐张打开每张图，看：
        - 右上角 / 角落是否有 logo（MMyolo/CSDN/百度文库/知乎/稻壳/博客名）
        - 是否是经典教科书图（手写数字+CNN/CIFAR/YOLOv8 官方架构/ResNet 残差）
        - 字是否清晰

【禁忌 E】每条批注必须可操作
    ✗ "这段需要优化"  →  ✓ "这段建议补一句 X"
    ✗ "格式不规范"    →  ✓ "选中后点工具栏 XX 按钮"
    ✗ "图片质量差"    →  ✓ "建议自己用 draw.io 画一张，或者去找原图替换"

──────────────────────────────────────────────────

其他注意事项：
- src 文件不能正在被 Word 打开，否则 zipfile 会读到旧版本
- dst 路径包含的目录会自动创建
- 同一段落最多放一条批注（多条批注会重叠在同一句话上，难读）
- 段落 idx 用 doc.paragraphs[idx] 查找：
      from docx import Document
      d = Document('学生原文.docx')
      for i, p in enumerate(d.paragraphs):
          if p.text.strip():
              print(i, p.text[:50])  # 不要打印 p.style.name 当结论用
"""

import os
import shutil
import zipfile
from datetime import datetime
from typing import List, Tuple, Optional

from lxml import etree

# Word XML namespaces
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
R_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def W(tag: str) -> str:
    """带 Word 命名空间的 XML tag。"""
    return f'{{{W_NS}}}{tag}'


def add_comments_to_docx(
    src: str,
    dst: str,
    annotations: List[Tuple[int, str]],
    author: str = '老师',
    initials: str = 'T',
    date: Optional[str] = None,
) -> str:
    """在学生原文 docx 上添加批注，生成新的 docx 文件。

    Args:
        src: 学生原文 docx 路径。
        dst: 目标 docx 路径（"老师批注版"）。父目录会自动创建。
        annotations: [(段落 idx, 批注文本), ...]
            段落 idx 对应 doc.paragraphs[idx]，是 body 直接子 <w:p> 的位置。
        author: 批注署名，默认"老师"。
        initials: 批注首字母缩写，Word 里显示在批注气泡上。
        date: ISO 8601 格式时间戳，None 时用当前时间。

    Returns:
        生成的 dst 路径。
    """
    if date is None:
        date = datetime.now().strftime('%Y-%m-%dT%H:%M:%SZ')

    os.makedirs(os.path.dirname(os.path.abspath(dst)), exist_ok=True)
    shutil.copy(src, dst)

    # 读取关键 XML
    with zipfile.ZipFile(dst, 'r') as z:
        doc_xml = z.read('word/document.xml')
        ct_xml = z.read('[Content_Types].xml')
        try:
            rels_xml = z.read('word/_rels/document.xml.rels')
        except KeyError:
            rels_xml = None

    # 解析 document.xml
    doc_tree = etree.fromstring(doc_xml)
    body = doc_tree.find(W('body'))
    paragraphs = body.findall(W('p'))

    # 构建 comments.xml 树
    comments_root = etree.Element(W('comments'), nsmap={'w': W_NS})

    inserted = 0
    for cid, (para_idx, text) in enumerate(annotations):
        if para_idx < 0 or para_idx >= len(paragraphs):
            print(f'  SKIP id={cid} idx={para_idx} (out of range 0..{len(paragraphs)-1})')
            continue

        p = paragraphs[para_idx]

        # 段落开头插入 commentRangeStart
        range_start = etree.Element(W('commentRangeStart'))
        range_start.set(W('id'), str(cid))
        p.insert(0, range_start)

        # 段落末尾追加 commentRangeEnd
        range_end = etree.SubElement(p, W('commentRangeEnd'))
        range_end.set(W('id'), str(cid))

        # 追加 commentReference run
        r = etree.SubElement(p, W('r'))
        rpr = etree.SubElement(r, W('rPr'))
        rstyle = etree.SubElement(rpr, W('rStyle'))
        rstyle.set(W('val'), 'CommentReference')
        ref = etree.SubElement(r, W('commentReference'))
        ref.set(W('id'), str(cid))

        # 添加 comment 到 comments.xml
        comment = etree.SubElement(comments_root, W('comment'))
        comment.set(W('id'), str(cid))
        comment.set(W('author'), author)
        comment.set(W('date'), date)
        comment.set(W('initials'), initials)
        for line in text.split('\n'):
            cp = etree.SubElement(comment, W('p'))
            cr = etree.SubElement(cp, W('r'))
            ct = etree.SubElement(cr, W('t'))
            ct.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
            ct.text = line
        inserted += 1

    # 修改 [Content_Types].xml — 注册 comments.xml
    ct_tree = etree.fromstring(ct_xml)
    has_comments_override = any(
        ov.get('PartName') == '/word/comments.xml'
        for ov in ct_tree.findall(f'{{{CT_NS}}}Override')
    )
    if not has_comments_override:
        ov = etree.SubElement(ct_tree, f'{{{CT_NS}}}Override')
        ov.set('PartName', '/word/comments.xml')
        ov.set('ContentType',
               'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml')

    # 修改 document.xml.rels — 添加 comments 关系
    if rels_xml:
        rels_tree = etree.fromstring(rels_xml)
    else:
        rels_tree = etree.Element(f'{{{R_NS}}}Relationships')

    has_comments_rel = any(
        r.get('Type', '').endswith('/comments')
        for r in rels_tree.findall(f'{{{R_NS}}}Relationship')
    )
    if not has_comments_rel:
        existing_ids = [r.get('Id') for r in rels_tree.findall(f'{{{R_NS}}}Relationship')]
        new_id = 'rIdComments'
        suffix = 0
        while new_id in existing_ids:
            suffix += 1
            new_id = f'rIdComments{suffix}'
        new_rel = etree.SubElement(rels_tree, f'{{{R_NS}}}Relationship')
        new_rel.set('Id', new_id)
        new_rel.set('Type',
                    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments')
        new_rel.set('Target', 'comments.xml')

    # 重新打包
    tmp_path = dst + '.tmp'
    with zipfile.ZipFile(dst, 'r') as z_in:
        with zipfile.ZipFile(tmp_path, 'w', zipfile.ZIP_DEFLATED) as z_out:
            for item in z_in.namelist():
                if item == 'word/document.xml':
                    z_out.writestr(item, etree.tostring(
                        doc_tree, xml_declaration=True, encoding='UTF-8', standalone=True))
                elif item == '[Content_Types].xml':
                    z_out.writestr(item, etree.tostring(
                        ct_tree, xml_declaration=True, encoding='UTF-8', standalone=True))
                elif item == 'word/_rels/document.xml.rels':
                    z_out.writestr(item, etree.tostring(
                        rels_tree, xml_declaration=True, encoding='UTF-8', standalone=True))
                else:
                    z_out.writestr(item, z_in.read(item))
            z_out.writestr('word/comments.xml', etree.tostring(
                comments_root, xml_declaration=True, encoding='UTF-8', standalone=True))

    shutil.move(tmp_path, dst)
    print(f'Inserted {inserted}/{len(annotations)} comments -> {dst}')
    return dst


def list_paragraphs(docx_path: str, only_non_empty: bool = True) -> None:
    """打印段落 idx 列表，方便定位批注的目标段落。

    Usage:
        from add_annotations import list_paragraphs
        list_paragraphs('学生原文.docx')
    """
    from docx import Document
    d = Document(docx_path)
    for i, p in enumerate(d.paragraphs):
        text = p.text.strip()
        if only_non_empty and not text:
            continue
        style = p.style.name if p.style else 'Normal'
        print(f'[{i}][{style}] {text[:80]}')


if __name__ == '__main__':
    # CLI 用法：python add_annotations.py <src.docx>
    # 打印段落列表，方便老师选择哪些段落要加批注
    import sys
    if len(sys.argv) >= 2:
        list_paragraphs(sys.argv[1])
    else:
        print('Usage: python add_annotations.py <学生原文.docx>')
        print('  打印所有段落 idx，方便选择批注定位。')
