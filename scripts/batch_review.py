# -*- coding: utf-8 -*-
"""
batch_review.py —— thesis-review skill 的批量评审驱动器

⚠️ 这是个**模板**，不能直接跑。Claude 在评审多篇论文时，按这个模板填充每篇的评分数据。

【为什么需要这个】老师丢多份论文时（"这 7 篇按严格档评"），如果一篇一篇手写代码会
很慢且容易出错。这个模板规范了批量评审的数据结构和执行流程。

【调用前必须做的事】每篇论文都要：
  1. 跑 inspect_doc.py 拿硬指标（字数/图表/文献/水印/AI）
  2. 用 view 工具逐张打开图片（看 logo/经典图）—— 详见 add_annotations.py 的【禁忌 D】
  3. 读论文关键章节判断内容
  4. 按 rubric.md 选定档位下评分
  5. 写出 13-20 条柔和批注 —— 详见 add_annotations.py 的【禁忌 A-E】

【数据结构】一篇论文的评审数据：

    REVIEW_TEMPLATE = {
        'name': '学生姓名',
        'sid': '学号',
        'title': '论文题目',
        'src_docx': r'/path/to/student/paper.docx',
        'word_count': 8537,
        'images': 4,           # 实际图片数（含校徽等）
        'fig_caps': 2,         # 图题数（图 X-X）
        'tab_caps': 3,         # 表题数
        'refs': 8,             # 文献条数
        'tier': 'strict',      # 'strict' / 'balanced' / 'lenient'
        'total_score': 76,     # 该档位下的建议总分
        'scores': {
            '选题与工作量': {
                'max_score': 20,
                'suggested_score': 16,
                'evaluation': '一句话评价',
                'evidence': ['第5章...', '第3.1.2节...'],
                'suggestions': ['具体改进建议1', '具体改进建议2'],
                'teacher_checks': ['教师内部判断1'],  # 可为空
            },
            # 内容完整性 / 自己的实操与成果 / 图表与展示质量 / 文献与格式规范 / 语言与表达
        },
        'issues': [
            {'severity': '🔴/🟡/🟢/✨', 'description': '...', 'location': '...', 'suggestion': '...'},
        ],
        'annotations': [
            # (段落 idx, 批注文本)
            # 严格档 15-25 条 / 平衡档 10-15 条 / 宽容档 5-10 条
            (30, '...'),
            # ……
        ],
    }

【运行】

    python batch_review.py

会依次产出每个学生的 5 个文件：
    {学号}-{姓名}-审阅报告.md
    {学号}-{姓名}-评分表.md
    {学号}-{姓名}-教师版.md
    {学号}-{姓名}-评分表.xlsx
    {学号}-{姓名}-批注版.docx
"""

import os
import sys
import shutil

# 加载 skill scripts
SKILL_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, SKILL_DIR)

from export_utils import generate_review_files
from add_annotations import add_comments_to_docx


def run_batch(reviews, analysis_dir, today='2026-06-12'):
    """批量执行评审

    Args:
        reviews: list[dict] —— 评审数据列表，每项见上面 REVIEW_TEMPLATE
        analysis_dir: str —— 分析报告根目录（如 r'C:/...\分析报告'）
        today: str —— 评审日期
    """
    for r in reviews:
        name = r['name']
        sid = r['sid']
        title = r['title']
        tier = r.get('tier', 'balanced')
        folder = os.path.join(analysis_dir, name)
        os.makedirs(folder, exist_ok=True)
        prefix = f'{sid}-{name}'

        # 计算总分和等级
        total = sum(s['suggested_score'] for s in r['scores'].values())
        grade = ('优秀' if total >= 90
                 else '良好' if total >= 80
                 else '中等' if total >= 70
                 else '及格' if total >= 60
                 else '不及格')

        tier_name = {'strict': '严格档', 'balanced': '平衡档', 'lenient': '宽容档'}[tier]

        # 评分总表
        score_table = ''
        for dim, s in r['scores'].items():
            max_s = s['max_score']
            sc = s['suggested_score']
            rate = round(sc / max_s * 100)
            score_table += f'| {dim} | {max_s} | {sc} | {rate}% |\n'

        # 逐维点评
        detail_eval = ''
        for dim, s in r['scores'].items():
            sc = s['suggested_score']
            max_s = s['max_score']
            detail_eval += f'\n### {dim}（{sc}/{max_s}）\n'
            detail_eval += f'- 评价：{s["evaluation"]}\n'
            detail_eval += f'- 证据：{"; ".join(s["evidence"])}\n'
            if s.get('suggestions'):
                detail_eval += f'- 改进：{"; ".join(s["suggestions"])}\n'

        # 问题清单
        issue_table = '| 严重度 | 问题 | 位置 | 修改建议 |\n|---|---|---|---|\n'
        for i in r['issues']:
            issue_table += f'| {i["severity"]} | {i["description"]} | {i["location"]} | {i["suggestion"]} |\n'

        # 1. 审阅报告 md
        md_path = os.path.join(folder, f'{prefix}-审阅报告.md')
        md = f"""# {title} — 审阅报告

## 一、基本信息
| 项目 | 内容 |
|---|---|
| 论文标题 | {title} |
| 类型 | 毕业设计 |
| 学号 | {sid} |
| 字数 | {r['word_count']}（要求 ≥8000） |
| 图表数 | 图 {r['images']}/{r['fig_caps']} ｜表 {r['tab_caps']}（要求 ≥10） |
| 参考文献 | {r['refs']} 条（要求 ≥10） |
| 审阅日期 | {today} |
| **评审档位** | **{tier_name}** |

## 二、评分总表（{total}/100 · {grade}）
| 维度 | 满分 | 建议得分 | 得分率 |
|---|---|---|---|
{score_table}| **合计** | **100** | **{total}** | **{total}%** |

## 三、逐维点评
{detail_eval}

## 四、关键问题清单
{issue_table}

## 五、给学生的话
（详见 批注版.docx——学生打开论文就能在每个位置看到具体建议。）

## 六、Claude 给老师的提醒
- 评审档位：**{tier_name}**
- 三档对比参考分见 教师版.md
- 学生版批注措辞柔和，可直接转发批注版.docx
"""
        with open(md_path, 'w', encoding='utf-8') as f:
            f.write(md)
        print(f'写完审阅报告: {md_path}')

        # 2. 评分表 md
        score_md_path = os.path.join(folder, f'{prefix}-评分表.md')
        score_md = f"""# {title} — 评分表

## 一、基本信息
| 项目 | 内容 |
|---|---|
| 论文标题 | {title} |
| 学号 | {sid} |
| 字数 / 图表 / 文献 | {r['word_count']} / {r['images']+r['tab_caps']} / {r['refs']} |
| 审阅日期 | {today} |
| **评审档位** | **{tier_name}** |

## 二、评分总表
| 维度 | 满分 | 建议得分 | 得分率 |
|---|---|---|---|
{score_table}| **合计** | **100** | **{total}** | **{total}%（{grade}）** |

## 三、关键问题清单
{issue_table}

## 四、教师复核清单
- [ ] 总分 {total} 是否合理
- [ ] 类型判断是否正确
- [ ] 是否触发"重要提醒"
- [ ] 是否需走查重 / AI 检测
- [ ] 评语可否直接发学生
"""
        with open(score_md_path, 'w', encoding='utf-8') as f:
            f.write(score_md)
        print(f'写完评分表: {score_md_path}')

        # 3. 教师版 md
        teacher_md_path = os.path.join(folder, f'{prefix}-教师版.md')
        teacher_md = f"""# {title} — 教师版（内部参考）

> ⚠️ 仅供老师内部使用。学生看 批注版.docx 和 审阅报告.md。

## 基本信息
| 项目 | 内容 |
|---|---|
| 论文标题 | {title} |
| 学号 | {sid} |
| 字数 / 图表 / 文献 | {r['word_count']} / {r['images']+r['tab_caps']} / {r['refs']} |
| **评审档位** | **{tier_name}** |
| 三档参考分 | 严格档预估 {max(60, total-6)} ｜平衡档预估 {total} ｜宽容档预估 {min(85, total+6)} |

## 评分总表
| 维度 | 满分 | 建议得分 |
|---|---|---|
{score_table}| **合计** | **100** | **{total}** |

## 关键问题清单
{issue_table}

## 一句话总评（{total}/100）
"""
        with open(teacher_md_path, 'w', encoding='utf-8') as f:
            f.write(teacher_md)
        print(f'写完教师版: {teacher_md_path}')

        # 4. xlsx
        metadata = {
            'title': title,
            'paper_type': '毕业设计',
            'word_count': str(r['word_count']),
            'subfield': '专科',
            'criteria': f'专科六维体系·{tier_name}（总分 100）',
            'date': today,
        }
        scores_data = {dim: {**s, 'teacher_checks': s.get('teacher_checks', [])} for dim, s in r['scores'].items()}
        result = generate_review_files(md_report_path=md_path, scores=scores_data, metadata=metadata, issues=r['issues'])
        # 重命名 xlsx
        src_xlsx = result['xlsx']
        dst_xlsx = os.path.join(folder, f'{prefix}-评分表.xlsx')
        if os.path.exists(src_xlsx) and src_xlsx != dst_xlsx:
            shutil.move(src_xlsx, dst_xlsx)
        # 删 docx
        src_docx_result = result.get('docx')
        if src_docx_result and os.path.exists(src_docx_result):
            os.remove(src_docx_result)
        print(f'写完 xlsx: {dst_xlsx}')

        # 5. 批注版 docx
        annot_path = os.path.join(folder, f'{prefix}-批注版.docx')
        try:
            add_comments_to_docx(
                src=r['src_docx'],
                dst=annot_path,
                annotations=r['annotations'],
                author='老师',
                initials='T',
            )
            print(f'写完批注版: {annot_path}')
        except Exception as e:
            print(f'批注失败 {name}: {e}')

    print(f'\n=== {len(reviews)} 篇评审完成 ===')


if __name__ == '__main__':
    # 示例：1 个学生的数据（实际使用时 Claude 会填充多个）
    EXAMPLE_REVIEWS = [
        {
            'name': '示例学生',
            'sid': '202409033000',
            'title': '示例论文标题',
            'src_docx': r'C:\path\to\paper.docx',
            'word_count': 8000,
            'images': 5,
            'fig_caps': 5,
            'tab_caps': 3,
            'refs': 10,
            'tier': 'balanced',
            'scores': {
                '选题与工作量': {'max_score': 20, 'suggested_score': 16, 'evaluation': '...', 'evidence': [], 'suggestions': []},
                '内容完整性': {'max_score': 20, 'suggested_score': 15, 'evaluation': '...', 'evidence': [], 'suggestions': []},
                '自己的实操与成果': {'max_score': 20, 'suggested_score': 14, 'evaluation': '...', 'evidence': [], 'suggestions': []},
                '图表与展示质量': {'max_score': 15, 'suggested_score': 10, 'evaluation': '...', 'evidence': [], 'suggestions': []},
                '文献与格式规范': {'max_score': 15, 'suggested_score': 12, 'evaluation': '...', 'evidence': [], 'suggestions': []},
                '语言与表达': {'max_score': 10, 'suggested_score': 8, 'evaluation': '...', 'evidence': [], 'suggestions': []},
            },
            'issues': [
                {'severity': '🟡 建议', 'description': '...', 'location': '...', 'suggestion': '...'},
            ],
            'annotations': [
                (30, '...'),
            ],
        },
    ]

    print('这是模板示例，不会真的执行。Claude 调用时填充真实数据。')
    # run_batch(EXAMPLE_REVIEWS, r'C:\path\to\分析报告')
