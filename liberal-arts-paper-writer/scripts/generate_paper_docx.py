# -*- coding: utf-8 -*-
"""
文科论文 Word 文档生成器

两种用法：
1. 默认示例版式（宋体/黑体，具体格式按学校或期刊要求调整）
2. 套模板：
    - template_path=模板.docx  → 载入模板后在末尾追加，不替换占位内容
   - style={...}              → 用字典逐项覆盖字体、字号、行距、缩进、页边距
"""

import os
import sys
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn


DEFAULTS = {
    'title': {'cn': '黑体', 'en': 'Times New Roman', 'size': 16, 'bold': True, 'align': 'center'},
    'heading': {'cn': '黑体', 'en': 'Times New Roman', 'size': 14, 'bold': True, 'align': 'left'},
    'abstract_title': {'cn': '黑体', 'en': 'Times New Roman', 'size': 12, 'bold': True},
    'body': {'cn': '宋体', 'en': 'Times New Roman', 'size': 12, 'first_indent': 0.74, 'line': None},
    'ref': {'cn': '宋体', 'en': 'Times New Roman', 'size': 10.5},
    'margins': {'top': 2.54, 'bottom': 2.54, 'left': 3.17, 'right': 3.17},
}

ALIGN = {
    'left': WD_ALIGN_PARAGRAPH.LEFT,
    'center': WD_ALIGN_PARAGRAPH.CENTER,
    'right': WD_ALIGN_PARAGRAPH.RIGHT,
    'justify': WD_ALIGN_PARAGRAPH.JUSTIFY,
}


def _merge_style(style):
    """把用户给的 style 合并进默认值，只覆盖出现过的键。"""
    merged = {k: dict(v) for k, v in DEFAULTS.items()}
    for block, cfg in (style or {}).items():
        if block in merged and isinstance(cfg, dict):
            merged[block].update(cfg)
    return merged


def _fmt_run(run, cfg):
    if not cfg:
        return
    if cfg.get('en'):
        run.font.name = cfg['en']
    if cfg.get('size'):
        run.font.size = Pt(cfg['size'])
    if cfg.get('bold') is not None:
        run.font.bold = cfg['bold']
    cn = cfg.get('cn')
    if not cn:
        return
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = rPr.makeelement(qn('w:rFonts'), {})
        rPr.append(rFonts)
    rFonts.set(qn('w:eastAsia'), cn)
    if cfg.get('en'):
        rFonts.set(qn('w:ascii'), cfg['en'])
        rFonts.set(qn('w:hAnsi'), cfg['en'])


def _fmt_para(para, cfg):
    if not cfg:
        return
    if cfg.get('align') in ALIGN:
        para.alignment = ALIGN[cfg['align']]
    if cfg.get('first_indent'):
        para.paragraph_format.first_line_indent = Cm(cfg['first_indent'])
    if cfg.get('line'):
        para.paragraph_format.line_spacing = Pt(cfg['line'])


def _has_style(doc, name):
    try:
        doc.styles[name]
        return True
    except KeyError:
        return False


def create_paper_document(title, abstract, keywords, sections, references, output_path,
                          style=None, template_path=None):
    """
    生成论文 Word 文档

    参数:
        title: 论文标题
        abstract: 摘要内容
        keywords: 关键词列表
        sections: 正文章节列表，元素为 {'title': '章节标题', 'content': ['段落', ...]}
        references: 参考文献列表
        output_path: 输出文件路径
        style: 可选，字体、字号、段落格式和页边距字典；未给出的键从 DEFAULTS 合并
        template_path: 可选，.docx 样板路径；在底稿末尾追加，不定位替换占位内容
    """
    use_template = bool(template_path)
    if use_template:
        doc = Document(template_path)
    else:
        doc = Document()

    custom = _merge_style(style)
    apply_explicit = (not use_template) or bool(style)

    def style_run(run, cfg):
        if apply_explicit:
            _fmt_run(run, cfg)

    def style_para(para, cfg):
        if apply_explicit:
            _fmt_para(para, cfg)

    if (not use_template) or (style or {}).get('margins'):
        margins = custom['margins']
        for section in doc.sections:
            section.top_margin = Cm(margins['top'])
            section.bottom_margin = Cm(margins['bottom'])
            section.left_margin = Cm(margins['left'])
            section.right_margin = Cm(margins['right'])

    def para_style(name):
        if use_template and _has_style(doc, name):
            return doc.add_paragraph(style=name)
        return doc.add_paragraph()

    title_para = para_style('Title')
    title_run = title_para.add_run(title)
    style_run(title_run, custom['title'])
    style_para(title_para, custom['title'])

    doc.add_paragraph()

    abstract_title = para_style('Heading 2')
    at_run = abstract_title.add_run('【摘要】')
    style_run(at_run, custom['abstract_title'])

    abstract_para = doc.add_paragraph()
    abstract_run = abstract_para.add_run(abstract)
    style_run(abstract_run, custom['body'])
    style_para(abstract_para, custom['body'])

    keywords_para = doc.add_paragraph()
    kw_title_run = keywords_para.add_run('【关键词】')
    style_run(kw_title_run, custom['abstract_title'])
    kw_run = keywords_para.add_run('；'.join(keywords))
    style_run(kw_run, custom['body'])

    doc.add_paragraph()

    for section in sections:
        section_title = para_style('Heading 1')
        st_run = section_title.add_run(section['title'])
        style_run(st_run, custom['heading'])
        style_para(section_title, custom['heading'])

        for paragraph_text in section['content']:
            content_para = doc.add_paragraph()
            content_run = content_para.add_run(paragraph_text)
            style_run(content_run, custom['body'])
            style_para(content_para, custom['body'])

    doc.add_paragraph()

    ref_title = para_style('Heading 1')
    rt_run = ref_title.add_run('参考文献')
    style_run(rt_run, custom['heading'])
    style_para(ref_title, custom['heading'])

    for i, ref in enumerate(references, 1):
        ref_para = doc.add_paragraph()
        ref_run = ref_para.add_run('[%d] %s' % (i, ref))
        style_run(ref_run, custom['ref'])

    doc.save(output_path)
    print('文档已保存至: %s' % output_path)
    return output_path


def create_sample_paper():
    """创建示例论文（默认版式）"""
    title = '人工智能在教育中的应用研究'

    abstract = ('随着人工智能技术的快速发展，其在教育领域的应用日益广泛。本文通过文献综述和案例分析，'
                '系统梳理了人工智能在教育中的应用现状，包括智能辅导系统、自适应学习平台、教育机器人等方面。'
                '研究发现，人工智能技术能够有效提升教学效率、个性化学习体验和教育管理质量。'
                '然而，当前应用仍面临数据隐私、技术伦理、教师角色转变等挑战。'
                '本文最后提出了促进人工智能与教育深度融合的对策建议。')

    keywords = ['人工智能', '教育应用', '智能教育', '个性化学习', '教育技术']

    sections = [
        {
            'title': '一、引言',
            'content': [
                '近年来，人工智能技术取得了突破性进展，其在各个领域的应用日益深入。在教育领域，人工智能技术的应用正在引发一场深刻的教育变革。',
                '本研究旨在系统梳理人工智能在教育中的应用现状，分析其面临的挑战，并提出促进人工智能与教育深度融合的对策建议。'
            ]
        },
        {
            'title': '二、人工智能教育应用的理论基础',
            'content': [
                '人工智能在教育中的应用有着深厚的理论基础。建构主义学习理论强调学习者主动建构知识的过程，为智能辅导系统的设计提供了理论指导。',
                '认知负荷理论关注学习过程中的信息加工机制，为智能教学系统的界面设计和内容呈现提供了重要参考。'
            ]
        },
    ]

    references = [
        '余胜泉, 王琦. 人工智能教师的未来角色[J]. 开放教育研究, 2019, 25(1): 16-28.',
        '祝智庭, 彭红超. 智慧教育新发展：从翻转课堂到智慧课堂及智慧学习空间[J]. 开放教育研究, 2016, 22(1): 18-26.',
    ]

    output_path = os.path.join(os.path.dirname(__file__), '..', '示例论文_人工智能在教育中的应用研究.docx')
    output_path = os.path.abspath(output_path)

    return create_paper_document(title, abstract, keywords, sections, references, output_path)


if __name__ == '__main__':
    create_sample_paper()
