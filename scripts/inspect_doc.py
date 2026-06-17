#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
inspect_doc.py —— 毕业设计 / 岗位实践报告 客观指标体检

用法:
    python3 inspect_doc.py 学生论文.docx [--render]

它做的是“机器能数清楚”的部分，输出一份 JSON 体检单：
    - 总字数（中文字 + 数字，近似毕设“字数”口径）
    - 图片清单：像素尺寸、内嵌DPI、文件大小、疑似低清/小图
    - 图题(图x-x / 图x.x) 与 表题(表x-x / 表x.x) 数量
    - 参考文献条数([1]..[N])
    - 风险词扫描：XXX公司 / 水印常见来源 / AI口头禅 等
    - 加 --render 时把每页导出成图片，方便人工看排版和图

主观判断（内容好不好、截图蠢不蠢）交给上层的 Claude 去看，这里只给硬数据。
"""
import sys, os, re, json, zipfile, subprocess, io
from xml.etree import ElementTree as ET

NS = {
    'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'wp': 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
}

# 水印 / 来源常见关键词（图片里若印着这些，多半是网上扒的或带水印）
WATERMARK_HINTS = [
    'csdn', 'CSDN', '百度文库', '知乎', '简书', '博客园', 'cnblogs',
    '豆丁', 'docin', '原创力', 'max.book118', '稻壳', 'zhihu',
    'bilibili', '哔哩哔哩', 'water', 'watermark', 'VIP', '仅供学习',
]
# AI 生成常见口头禅（出现多说明可能是AI直接写的，仅作提示）
AI_PHRASES = [
    '综上所述', '总而言之', '值得注意的是', '需要指出的是', '在当今',
    '随着科技的不断发展', '首先,其次,再次,最后', '本文将', '深入探讨',
    '不仅仅', '至关重要', '在这个', '让我们', '总的来说',
]
RISK_COMPANY = ['XXX公司', 'xxx公司', 'XX公司', '某某公司', 'XXX有限公司']


def read_zip_xml(z, name):
    try:
        return z.read(name)
    except KeyError:
        return b''


def get_paragraphs(z):
    """返回段落文本列表（保留段落边界，便于识别参考文献条目）。"""
    data = read_zip_xml(z, 'word/document.xml')
    if not data:
        return []
    root = ET.fromstring(data)
    paras = []
    for p in root.iter('{%s}p' % NS['w']):
        runs = [n.text for n in p.iter('{%s}t' % NS['w']) if n.text]
        paras.append(''.join(runs))
    return paras


def get_full_text(z):
    return '\n'.join(get_paragraphs(z))


def count_words(text):
    cn = len(re.findall(r'[\u4e00-\u9fff]', text))          # 中文字
    digits = len(re.findall(r'[0-9]', text))                 # 数字
    en_words = len(re.findall(r'[A-Za-z]+', text))           # 英文按词
    # 毕设“字数”一般按中文字符为主，数字算字，英文一个单词约算1字
    approx = cn + digits + en_words
    return {'chinese_chars': cn, 'digits': digits,
            'english_words': en_words, 'approx_total': approx}


def inspect_images(z):
    out = []
    for name in z.namelist():
        if not name.startswith('word/media/'):
            continue
        if not os.path.basename(name):   # 跳过目录项 / 空名
            continue
        raw = z.read(name)
        if not raw:
            continue
        rec = {'file': os.path.basename(name), 'bytes': len(raw),
               'kb': round(len(raw) / 1024, 1)}
        try:
            from PIL import Image
            im = Image.open(io.BytesIO(raw))
            rec['format'] = im.format
            rec['width_px'], rec['height_px'] = im.size
            dpi = im.info.get('dpi')
            rec['dpi'] = [round(float(d)) for d in dpi] if dpi else None
            mn = min(im.size)
            # 经验阈值：最短边 < 600px 基本不可能是 300dpi 的清晰原图
            rec['suspect_lowres'] = mn < 600
            rec['suspect_tiny'] = mn < 300
        except Exception as e:
            rec['format'] = 'unreadable'
            rec['error'] = str(e)
        out.append(rec)
    out.sort(key=lambda r: r['file'])
    return out


def count_captions(text):
    fig = re.findall(r'图\s?\d+[\-\.．]\d+', text)
    tab = re.findall(r'表\s?\d+[\-\.．]\d+', text)
    return {'figure_captions': len(fig), 'table_captions': len(tab),
            'figure_samples': fig[:8], 'table_samples': tab[:8]}


def count_references(paras):
    """统计参考文献数。三种方式取最大者：
    A) 段落以 [数字] 开头的条目数（带编号格式）
    B) "参考文献"章节后到"致谢"前之间像文献条目的段落数（无编号格式）
    C) 全文找连续 ≥5 条文献模式段落，识别为参考文献章节（学生没写章节标题时的兜底）

    方式 B/C 用启发式：段落含期刊/学位论文关键词、年份、DOI、姓名.等。
    """
    # 文献条目特征关键词（共用）
    REF_PATTERNS = [
        r'\[[JDMCAR]\]',           # [J] [D] [M] [C] 等文献类型
        r'\[J/OL\]', r'\[EB/OL\]',
        r'\d{4}[,.：:、]',         # 年份 + 标点
        r'\d{4}\(\d+\)',           # 年(期)
        r'\d{4}年',
        r'\d{4}-\d{2}-\d{2}',      # 日期 2026-05-18
        r'DOI[:：]',
        r'出版社',
        r'期刊',
        r'\[OL\]',
        r'http[s]?://',
        r':\d+-\d+',               # 页码 :45-49
        r'\d+\(\d+\):\d+',         # 卷(期):页码
        r'\.\(\d{4}\)\.',           # .(2026). GB/T 7714 新版常见
        r'^\s*[一-鿿\w]+[,，&][一-鿿\w]+',  # "姓名,姓名" 多作者
        r'^\s*[一-鿿]{2,4}[\.。]',    # "姓名."(中文 2-4 字 + 点) - 单作者
    ]
    REF_PATTERN_REGEX = re.compile('|'.join(REF_PATTERNS), re.IGNORECASE)

    def is_ref_entry(text):
        """判断单段是不是像文献条目（不只看开头，看整段是否含文献特征）"""
        if len(text) < 15:  # 太短
            return False
        if len(text) > 500:  # 太长（一般文献条目 50-300 字）
            return False
        if REF_PATTERN_REGEX.search(text):
            return True
        if re.match(r'^\s*\[\d+\]', text):
            return True
        return False

    # A: 方括号编号
    entry_nums = []
    for p in paras:
        m = re.match(r'^\s*\[(\d+)\]', p)
        if m:
            entry_nums.append(int(m.group(1)))
    distinct_bracket = sorted(set(entry_nums))
    gaps = []
    if distinct_bracket:
        full = set(range(1, max(distinct_bracket) + 1))
        gaps = sorted(full - set(distinct_bracket))

    # B: 参考文献章节段落数（无编号格式也算）
    ref_section_count = 0
    in_ref = False
    # 更宽松的章节匹配：去掉所有空格再匹配
    def is_ref_header(text):
        clean = re.sub(r'\s+', '', text)
        if len(clean) > 30:
            return False
        return any(h in clean for h in ('参考文献', 'REFERENCES', 'References'))
    def is_end_header(text):
        clean = re.sub(r'\s+', '', text)
        if len(clean) > 30:
            return False
        return any(h in clean for h in ('致谢', '附录', 'Acknowledg', '后记'))

    for p in paras:
        text = p.strip()
        if not text:
            continue
        if is_ref_header(text):
            in_ref = True
            continue
        if in_ref and is_end_header(text):
            in_ref = False
            continue
        if in_ref and is_ref_entry(text):
            ref_section_count += 1

    # C: 兜底——全文找连续 ≥5 条文献模式段落（学生没写"参考文献"标题时）
    ref_run_count = 0
    if ref_section_count < 5:  # B 没找到或太少时启用 C
        # 扫描全文，找连续文献段
        current_run = 0
        best_run = 0
        in_run = False
        for p in paras:
            text = p.strip()
            if not text:
                continue
            if is_ref_header(text) or is_end_header(text):
                # 章节边界，断开
                if current_run > best_run:
                    best_run = current_run
                current_run = 0
                in_run = False
                continue
            if is_ref_entry(text):
                current_run += 1
                in_run = True
            else:
                if current_run > best_run:
                    best_run = current_run
                # 允许 1 段非文献（可能空行或单独的"参考文献"标题）
                current_run = max(0, current_run - 1) if current_run > 0 else 0
        if current_run > best_run:
            best_run = current_run
        if best_run >= 5:
            ref_run_count = best_run

    # 取三者最大值
    actual_count = max(len(distinct_bracket), ref_section_count, ref_run_count)

    # 检测方法
    if len(distinct_bracket) >= max(ref_section_count, ref_run_count):
        method = 'bracket'
    elif ref_section_count >= ref_run_count:
        method = 'section'
    else:
        method = 'run_heuristic'  # 兜底启发式（学生没写参考文献标题）

    return {
        'ref_count': actual_count,
        'ref_count_bracketed': len(distinct_bracket),
        'ref_count_section': ref_section_count,
        'ref_count_run': ref_run_count,
        'max_index': max(distinct_bracket) if distinct_bracket else 0,
        'missing_numbers': gaps,
        'has_bracket_format': len(distinct_bracket) > 0,
        'detection_method': method,
    }


def scan_risks(text):
    found_company = [w for w in RISK_COMPANY if w in text]
    found_wm = [w for w in WATERMARK_HINTS if w.lower() in text.lower()]
    ai_hits = {p: text.count(p) for p in AI_PHRASES if p in text}
    return {'company_placeholder': found_company,
            'watermark_words_in_text': found_wm,
            'ai_phrase_hits': ai_hits}


def render_pages(path):
    base = os.path.splitext(os.path.basename(path))[0]
    workdir = '/tmp/thesis_render'
    os.makedirs(workdir, exist_ok=True)
    try:
        subprocess.run(['soffice', '--headless', '--convert-to', 'pdf',
                        '--outdir', workdir, path],
                       check=True, capture_output=True, timeout=180)
        pdf = os.path.join(workdir, base + '.pdf')
        subprocess.run(['pdftoppm', '-jpeg', '-r', '120', pdf,
                        os.path.join(workdir, 'page')],
                       check=True, capture_output=True, timeout=180)
        pages = sorted(p for p in os.listdir(workdir) if p.startswith('page') and p.endswith('.jpg'))
        return {'page_dir': workdir, 'pages': [os.path.join(workdir, p) for p in pages]}
    except Exception as e:
        return {'error': str(e)}


def main():
    if len(sys.argv) < 2:
        print('用法: python3 inspect_doc.py 学生论文.docx [--render]')
        sys.exit(1)
    path = sys.argv[1]
    do_render = '--render' in sys.argv[2:]

    with zipfile.ZipFile(path) as z:
        paras = get_paragraphs(z)
        text = '\n'.join(paras)
        report = {
            'file': os.path.basename(path),
            'word_count': count_words(text),
            'images': inspect_images(z),
            'captions': count_captions(text),
            'references': count_references(paras),
            'risks': scan_risks(text),
        }
    report['image_count'] = len(report['images'])
    report['lowres_images'] = [i['file'] for i in report['images'] if i.get('suspect_lowres')]

    # ⚠️ 强制提醒：脚本只能告诉你像素数，看不出图是不是网图/经典教科书图
    report['_warnings'] = [
        '⚠️ 脚本只能告诉你图片像素和 dpi——看不出图是不是网图、是不是经典教科书图、有没有 logo。',
        '⚠️ Claude 必须用 view 工具逐张打开每张图，看右上角是否有 logo（MMyolo/CSDN/百度文库/知乎/稻壳/博客名等）',
        '⚠️ 也要看是否是经典教科书图（手写数字+CNN/CIFAR/YOLOv8 官方架构图/ResNet 残差图等）',
        '⚠️ 详见 references/checklist.md 第五节"图片审查"和 references/comment_bank.md"图片审查"章节',
        '⚠️ 文献条数检测：方括号编号和章节段落数取较大值。若两者差距大，可能正文用编号格式但参考文献条目未带 [N]——这是格式问题，要提醒学生',
        '⚠️ 格式问题判断：不要靠 python-docx 的 style.name 单独下结论——学生用 WPS 写的，styleId 跟样式名映射不一致。详见 SKILL.md 的"三大低级错误禁忌"',
    ]

    if do_render:
        report['render'] = render_pages(path)

    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
