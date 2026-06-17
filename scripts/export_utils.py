#!/usr/bin/env python3
"""
评审报告导出工具。
将 Markdown 评审报告自动转换为 .docx（Word）和 .xlsx（Excel）格式。
"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))

from typing import Dict, List, Optional, Any
from datetime import datetime
import re
import logging

logger = logging.getLogger(__name__)

# ============================================================
# DOCX 导出
# ============================================================


def _is_table_separator(cells: List[str]) -> bool:
    """判断是否为 Markdown 表格分隔行 (如 |---|---|:--:|) 。"""
    if not cells:
        return False
    for c in cells:
        c = c.strip()
        if c and not all(ch in '-:' for ch in c):
            return False
    return True


def _is_empty_row(cells: List[str]) -> bool:
    """判断是否为空表格行。"""
    return all(not c.strip() for c in cells)


def _clean_md_text(text: str) -> str:
    """清除 Markdown 内联格式标记，保留纯文本。"""
    # 去除 **bold**
    text = re.sub(r'\*\*(.+?)\*\*', r'\1', text)
    # 去除 *italic*
    text = re.sub(r'(?<!\*)\*(?!\*)(.+?)(?<!\*)\*(?!\*)', r'\1', text)
    # 去除 `code`
    text = re.sub(r'`([^`]+)`', r'\1', text)
    # 去除链接 [text](url) → text
    text = re.sub(r'\[([^\]]+)\]\([^)]+\)', r'\1', text)
    # 去除图片 ![alt](url)
    text = re.sub(r'!\[([^\]]*)\]\([^)]+\)', r'\1', text)
    # 去除 HTML 标签
    text = re.sub(r'<[^>]+>', '', text)
    return text


def md_report_to_docx(md_path: str, output_path: Optional[str] = None) -> str:
    """
    将 Markdown 格式的评审报告转换为 .docx 文件。
    自动清除 markdown 格式标记，生成干净的 Word 文档。

    Args:
        md_path: Markdown 报告文件路径
        output_path: 输出 .docx 路径（默认同名 .docx）

    Returns:
        生成的 .docx 文件路径
    """
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn

    if output_path is None:
        output_path = str(Path(md_path).with_suffix('.docx'))

    with open(md_path, 'r', encoding='utf-8') as f:
        content = f.read()

    doc = Document()

    # 设置默认字体
    style = doc.styles['Normal']
    font = style.font
    font.name = '宋体'
    font.size = Pt(11)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    lines = content.split('\n')

    i = 0
    in_table = False
    table_rows: List[List[str]] = []

    while i < len(lines):
        line = lines[i].rstrip()
        stripped = line.strip()

        # ---- 表格处理 ----
        if stripped.startswith('|'):
            if not in_table:
                in_table = True
                table_rows = []

            cells = [c.strip() for c in stripped.split('|')[1:-1]]

            # 跳过表头分隔行 (|---|:--:|---|)
            if _is_table_separator(cells):
                i += 1
                continue
            # 跳过空行
            if _is_empty_row(cells):
                i += 1
                continue

            table_rows.append(cells)
            i += 1
            continue

        # 表格结束 — 写入表格并重置
        if in_table:
            in_table = False
            if table_rows:
                _add_table_to_doc(doc, table_rows)
            table_rows = []

        # ---- 标题处理 ----
        if stripped.startswith('# ') and not stripped.startswith('## '):
            text = _clean_md_text(stripped[2:])
            heading = doc.add_heading(text, level=1)
            heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif stripped.startswith('## '):
            text = _clean_md_text(stripped[3:])
            doc.add_heading(text, level=2)
        elif stripped.startswith('### '):
            text = _clean_md_text(stripped[4:])
            doc.add_heading(text, level=3)
        elif stripped.startswith('#### '):
            text = _clean_md_text(stripped[5:])
            doc.add_heading(text, level=4)

        # ---- 分隔线（跳过） ----
        elif re.match(r'^[-*_]{3,}$', stripped):
            pass

        # ---- checklist ----
        elif stripped.startswith('- [ ]') or stripped.startswith('- [x]'):
            checked = stripped.startswith('- [x]')
            text = _clean_md_text(re.sub(r'-\s*\[[ x]\]\s*', '', stripped))
            p = doc.add_paragraph(f"{'☑' if checked else '☐'} {text}")
            p.style = 'List Bullet'

        # ---- 无序列表 ----
        elif stripped.startswith('- ') or stripped.startswith('* '):
            text = _clean_md_text(re.sub(r'^[\s]*[-*]\s+', '', stripped))
            p = doc.add_paragraph(text)
            p.style = 'List Bullet'

        # ---- 有序列表 ----
        elif re.match(r'^\d+[\.\)]\s', stripped):
            text = _clean_md_text(re.sub(r'^\d+[\.\)]\s+', '', stripped))
            p = doc.add_paragraph(text)
            p.style = 'List Number'

        # ---- 引用块 ----
        elif stripped.startswith('> '):
            text = _clean_md_text(stripped[2:])
            p = doc.add_paragraph(text)
            p.paragraph_format.left_indent = Cm(1)
            for run in p.runs:
                run.italic = True

        # ---- 普通段落 ----
        elif stripped:
            text = _clean_md_text(stripped)
            doc.add_paragraph(text)

        i += 1

    # 处理文件末尾残留的表格
    if in_table and table_rows:
        _add_table_to_doc(doc, table_rows)

    # 注意：不要加"本报告由 paper-review-cskill 自动生成"页脚
    # 学生看的审阅报告 PDF 必须像真老师写的，不能出现 AI 生成痕迹

    doc.save(output_path)
    logger.info(f"✅ DOCX saved: {output_path}")
    return output_path


def _add_table_to_doc(doc, rows: List[List[str]]):
    """在文档中添加表格。"""
    from docx.shared import Pt

    if not rows:
        return

    num_cols = max(len(r) for r in rows)
    table = doc.add_table(rows=len(rows), cols=num_cols, style='Table Grid')
    try:
        from docx.enum.table import WD_TABLE_ALIGNMENT
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
    except (ImportError, AttributeError):
        table.alignment = 1  # CENTER fallback

    for i, row_data in enumerate(rows):
        for j, cell_text in enumerate(row_data):
            if j < num_cols:
                cell = table.cell(i, j)
                cell.text = _clean_md_text(cell_text)

                # 表头行加粗
                if i == 0:
                    for paragraph in cell.paragraphs:
                        for run in paragraph.runs:
                            run.bold = True
                            run.font.size = Pt(10)


# ============================================================
# XLSX 导出
# ============================================================


def scores_to_xlsx(
    scores: Dict[str, Dict[str, Any]],
    metadata: Dict[str, str],
    issues: Optional[List[Dict[str, str]]] = None,
    output_path: str = "评分表.xlsx",
) -> str:
    """
    将评审评分数据导出为格式化的 .xlsx 文件。

    Args:
        scores: 评分数据, 格式:
            {
                '选题与问题定义': {
                    'max_score': 15, 'suggested_score': 13,
                    'evaluation': '...', 'evidence': ['...'],
                    'suggestions': ['...'], 'teacher_checks': ['...']
                },
                ...
            }
        metadata: 论文元数据
        issues: 关键问题列表（可选）
        output_path: 输出文件路径

    Returns:
        生成的 .xlsx 文件路径
    """
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill, numbers
    from openpyxl.utils import get_column_letter

    wb = Workbook()

    # ========== Sheet 1: 评分总表 ==========
    ws1 = wb.active
    ws1.title = "评分总表"

    # 样式定义
    header_font = Font(name='微软雅黑', size=12, bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    title_font = Font(name='微软雅黑', size=16, bold=True)
    normal_font = Font(name='微软雅黑', size=10)
    bold_font = Font(name='微软雅黑', size=10, bold=True)
    center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left_align = Alignment(horizontal='left', vertical='center', wrap_text=True)
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )
    total_fill = PatternFill(start_color='D9E2F3', end_color='D9E2F3', fill_type='solid')

    # 标题
    ws1.merge_cells('A1:I1')
    ws1['A1'] = '论文评审评分表'
    ws1['A1'].font = title_font
    ws1['A1'].alignment = center_align

    # 基本信息区域
    info_fields = [
        ('论文标题', metadata.get('title', '')),
        ('论文类型', metadata.get('paper_type', '')),
        ('论文字数', metadata.get('word_count', '')),
        ('检测子领域', metadata.get('subfield', '')),
        ('评审日期', metadata.get('date', datetime.now().strftime('%Y-%m-%d'))),
        ('评分标准', metadata.get('criteria', '默认七维体系（总分100）')),
    ]

    for idx, (label, value) in enumerate(info_fields, start=3):
        ws1.cell(row=idx, column=1, value=label).font = bold_font
        ws1.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=4)
        ws1.cell(row=idx, column=2, value=value).font = normal_font

    # 评分表头
    score_start_row = 10
    score_headers = ['维度', '满分', '建议得分', '得分率', '等级', '文本证据', '评价摘要', '改进建议', '教师复核点']
    for col, header in enumerate(score_headers, 1):
        cell = ws1.cell(row=score_start_row, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_align
        cell.border = thin_border

    # 评分数据
    total_score = 0
    total_max = 0
    row = score_start_row + 1
    for dim_name, dim_data in scores.items():
        max_s = dim_data.get('max_score', 0)
        suggested_s = dim_data.get('suggested_score', 0)
        pct = f"{suggested_s / max_s * 100:.0f}%" if max_s > 0 else '—'
        level = _get_score_level(suggested_s / max_s * 100) if max_s > 0 else '—'

        values = [
            dim_name, max_s, suggested_s, pct, level,
            '; '.join(dim_data.get('evidence', []))[:200] if dim_data.get('evidence') else '—',
            dim_data.get('evaluation', '')[:200],
            '; '.join(dim_data.get('suggestions', []))[:200] if dim_data.get('suggestions') else '—',
            '; '.join(dim_data.get('teacher_checks', []))[:100] if dim_data.get('teacher_checks') else '—',
        ]

        for col, val in enumerate(values, 1):
            cell = ws1.cell(row=row, column=col, value=val)
            cell.font = normal_font
            cell.alignment = center_align if col <= 5 else left_align
            cell.border = thin_border

        total_score += suggested_s
        total_max += max_s
        row += 1

    # 合计行
    total_pct = f"{total_score / total_max * 100:.0f}%" if total_max > 0 else '—'
    total_level = _get_score_level(total_score / total_max * 100) if total_max > 0 else '—'
    total_values = ['合计', total_max, total_score, total_pct, total_level, '', '', '', '']
    for col, val in enumerate(total_values, 1):
        cell = ws1.cell(row=row, column=col, value=val)
        cell.font = bold_font
        cell.fill = total_fill
        cell.alignment = center_align if col <= 5 else left_align
        cell.border = thin_border

    # 列宽
    col_widths = [18, 8, 10, 8, 8, 30, 35, 30, 20]
    for col, width in enumerate(col_widths, 1):
        ws1.column_dimensions[get_column_letter(col)].width = width

    # ========== Sheet 2: 关键问题清单 ==========
    ws2 = wb.create_sheet("关键问题清单")

    ws2.merge_cells('A1:F1')
    ws2['A1'] = '关键问题与修改建议'
    ws2['A1'].font = title_font
    ws2['A1'].alignment = center_align

    issue_headers = ['序号', '严重程度', '问题描述', '位置定位', '修改建议', '参考范例']
    for col, header in enumerate(issue_headers, 1):
        cell = ws2.cell(row=3, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center_align
        cell.border = thin_border

    if issues:
        severity_colors = {
            '严重': PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid'),
            '重要': PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid'),
            '改进': PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid'),
        }
        for idx, issue in enumerate(issues, 1):
            sev = issue.get('severity', '改进')
            sev_fill = severity_colors.get(sev, PatternFill())
            values = [idx, sev, issue.get('problem', ''), issue.get('location', ''),
                      issue.get('suggestion', ''), issue.get('example', '')]
            for col, val in enumerate(values, 1):
                cell = ws2.cell(row=3 + idx, column=col, value=val)
                cell.font = normal_font
                cell.alignment = center_align if col <= 2 else left_align
                cell.border = thin_border
                if col == 2:
                    cell.fill = sev_fill

    issue_widths = [8, 10, 35, 15, 35, 35]
    for col, width in enumerate(issue_widths, 1):
        ws2.column_dimensions[get_column_letter(col)].width = width

    # ========== Sheet 3: 评审汇总 ==========
    ws3 = wb.create_sheet("评审汇总")
    ws3.merge_cells('A1:B1')
    ws3['A1'] = '评审信息汇总'
    ws3['A1'].font = title_font
    ws3['A1'].alignment = center_align

    summary_items = [
        ('论文标题', metadata.get('title', '')),
        ('总分', f'{total_score}/{total_max} ({total_pct})'),
        ('综合等级', total_level),
        ('评审日期', metadata.get('date', datetime.now().strftime('%Y-%m-%d'))),
        # 移除 paper-review-cskill 字样 - 学生/老师看到的都是干净的报告
    ]
    for idx, (label, value) in enumerate(summary_items, 3):
        ws3.cell(row=idx, column=1, value=label).font = bold_font
        ws3.cell(row=idx, column=2, value=value).font = normal_font

    ws3.column_dimensions['A'].width = 15
    ws3.column_dimensions['B'].width = 50

    wb.save(output_path)
    logger.info(f"✅ XLSX saved: {output_path}")
    return output_path


def _get_score_level(percentage: float) -> str:
    """将百分比转换为等级标签。"""
    if percentage >= 90:
        return '优秀'
    elif percentage >= 80:
        return '良好'
    elif percentage >= 70:
        return '中等'
    elif percentage >= 60:
        return '及格'
    else:
        return '不及格'


def generate_review_files(
    md_report_path: str,
    scores: Dict[str, Dict[str, Any]],
    metadata: Dict[str, str],
    issues: Optional[List[Dict[str, str]]] = None,
    output_dir: Optional[str] = None,
) -> Dict[str, str]:
    """
    一键生成所有评审文件：MD → DOCX + XLSX。

    Args:
        md_report_path: 已有 Markdown 报告路径
        scores: 评分数据
        metadata: 论文元数据
        issues: 关键问题列表
        output_dir: 输出目录（默认同 Markdown 目录）

    Returns:
        {'docx': 'path/to/report.docx', 'xlsx': 'path/to/scores.xlsx'}
    """
    md_path = Path(md_report_path)
    if output_dir is None:
        output_dir = str(md_path.parent)

    base_name = md_path.stem

    # 生成 DOCX
    docx_path = str(Path(output_dir) / f"{base_name}.docx")
    docx_result = md_report_to_docx(md_report_path, docx_path)

    # 生成 XLSX
    xlsx_path = str(Path(output_dir) / f"{base_name}.xlsx")
    xlsx_result = scores_to_xlsx(scores, metadata, issues, xlsx_path)

    return {'docx': docx_result, 'xlsx': xlsx_result}


def main():
    """测试导出工具。"""
    print("Testing export utilities...\n")

    # 创建测试数据
    test_dir = Path(__file__).parent.parent / 'data' / 'reviews'
    test_dir.mkdir(parents=True, exist_ok=True)

    # 测试 DOCX 导出
    test_md = test_dir / 'test_report.md'
    test_md.write_text("""# 论文评审报告

## 一、基本信息

| 项目 | 内容 |
|------|------|
| 论文标题 | 测试论文 |
| 论文字数 | 5000 |
| 论文类型 | 课程论文 |

## 二、总体判断

这是一篇测试论文。总体质量良好。

**总分**：82/100（82%）
**综合评级**：良好

## 三、评分表

| 维度 | 满分 | 建议得分 | 得分率 |
|------|------|---------|--------|
| 选题与问题定义 | 15 | 13 | 87% |
| 领域认知与先进性 | 10 | 8 | 80% |
| 结构与逻辑 | 15 | 14 | 93% |
| 方法与论证 | 25 | 19 | 76% |
| 实验与证据 | 15 | 12 | 80% |
| 文献与规范 | 10 | 8 | 80% |
| 语言与表达 | 10 | 8 | 80% |
| **合计** | **100** | **82** | **82%** |

## 四、逐维详细评价

### 4.1 选题与问题定义（13/15）

**评价**：研究问题定义清晰，选题价值良好。

- 改进建议 1
- 改进建议 2

## 五、主要优点

1. 优点一
2. 优点二

## 七、学生评语

同学你好，论文整体不错。

## 八、教师复核清单

- [ ] 评分是否合理？
- [ ] 子领域是否准确？
""", encoding='utf-8')

    # 导出 DOCX
    docx_path = md_report_to_docx(str(test_md))
    print(f"✅ DOCX exported: {docx_path}")

    # 导出 XLSX
    scores = {
        '选题与问题定义': {'max_score': 15, 'suggested_score': 13, 'evaluation': '研究问题清晰',
                         'evidence': ['原文摘录1'], 'suggestions': ['改进1'], 'teacher_checks': []},
        '领域认知与先进性': {'max_score': 10, 'suggested_score': 8, 'evaluation': '领域把握良好',
                           'evidence': ['原文摘录2'], 'suggestions': [], 'teacher_checks': []},
        '结构与逻辑': {'max_score': 15, 'suggested_score': 14, 'evaluation': '结构完整',
                     'evidence': ['原文摘录3'], 'suggestions': [], 'teacher_checks': []},
        '方法与论证': {'max_score': 25, 'suggested_score': 19, 'evaluation': '方法合理',
                     'evidence': ['原文摘录4'], 'suggestions': ['增加理论分析'], 'teacher_checks': ['确认技术深度']},
        '实验与证据': {'max_score': 15, 'suggested_score': 12, 'evaluation': '实验全面',
                     'evidence': ['原文摘录5'], 'suggestions': ['补充消融实验'], 'teacher_checks': []},
        '文献与规范': {'max_score': 10, 'suggested_score': 8, 'evaluation': '文献覆盖广',
                     'evidence': ['原文摘录6'], 'suggestions': [], 'teacher_checks': []},
        '语言与表达': {'max_score': 10, 'suggested_score': 8, 'evaluation': '表达清晰',
                     'evidence': [], 'suggestions': [], 'teacher_checks': []},
    }

    metadata = {
        'title': '测试论文标题',
        'paper_type': '课程论文',
        'word_count': '5000',
        'subfield': '人工智能/机器学习',
        'date': datetime.now().strftime('%Y-%m-%d'),
        'criteria': '默认七维体系（总分100）',
    }

    issues = [
        {'severity': '重要', 'problem': '缺少对照实验', 'location': '第3.2节',
         'suggestion': '增加与baseline的对比实验', 'example': '参见 CVPR 2024 论文'},
        {'severity': '改进', 'problem': '文献时效性不足', 'location': '参考文献',
         'suggestion': '补充近3年顶会论文', 'example': ''},
    ]

    xlsx_path = scores_to_xlsx(scores, metadata, issues, str(test_dir / 'test_scores.xlsx'))
    print(f"✅ XLSX exported: {xlsx_path}")

    # 一键生成
    result = generate_review_files(str(test_md), scores, metadata, issues)
    print(f"\n✅ All files generated:")
    for fmt, path in result.items():
        size_kb = Path(path).stat().st_size / 1024
        print(f"  {fmt.upper()}: {path} ({size_kb:.1f} KB)")

    # 清理测试 md
    test_md.unlink(missing_ok=True)
    print("\n🧹 Test files cleaned.")


if __name__ == "__main__":
    main()
