# -*- coding: utf-8 -*-
"""
文科论文 Word 文档生成器

两种用法：
1. 默认示例版式（A4、宋体/黑体、正文首行缩进2字符，具体格式按学校或期刊要求调整）
2. 套模板：
    - template_path=模板.docx  → 载入模板后在末尾追加，不替换占位内容
   - style={...}              → 用字典逐项覆盖字体、字号、行距、缩进、页边距
"""

import os
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn


DEFAULTS = {
    'title': {'cn': '黑体', 'en': 'Times New Roman', 'size': 16, 'bold': True, 'align': 'center'},
    'heading': {'cn': '黑体', 'en': 'Times New Roman', 'size': 14, 'bold': True, 'align': 'left'},
    'abstract_title': {'cn': '黑体', 'en': 'Times New Roman', 'size': 12, 'bold': True},
    'body': {'cn': '宋体', 'en': 'Times New Roman', 'size': 12, 'first_indent': None, 'line': None},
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
    # None 表示按最终正文字号换算2字符；显式厘米值（包括0）优先。
    if merged['body']['first_indent'] is None:
        merged['body']['first_indent'] = 2 * merged['body']['size'] * 2.54 / 72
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
    if cfg.get('first_indent') is not None:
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
        style: 可选，字体、字号、段落格式和页边距字典；未给出的键从 DEFAULTS 合并。
               body.first_indent 单位为cm；None或未传时按最终字号换算2字符，0表示不缩进
        template_path: 可选，.docx 样板路径；在底稿末尾追加，不定位替换占位内容
                       输出与模板指向同一文件时抛出 ValueError，保留原模板
    """
    use_template = bool(template_path)
    if use_template:
        if (os.path.normcase(os.path.realpath(output_path)) ==
                os.path.normcase(os.path.realpath(template_path)) or
                (os.path.exists(output_path) and os.path.samefile(output_path, template_path))):
            raise ValueError('输出路径不能指向原模板，请另选文件名。')
        doc = Document(template_path)
    else:
        doc = Document()
        for section in doc.sections:
            section.page_width = Cm(21)
            section.page_height = Cm(29.7)

    doc.core_properties.author = 'user'
    doc.core_properties.last_modified_by = 'user'
    doc.core_properties.comments = ''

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

    abstract = ('本文档为版式示例，用于展示论文标题、摘要、关键词、章节及参考文献的排版。'
                '正文以人工智能教育应用为选题，演示研究问题与研究设计的表述，未开展系统文献综述、'
                '案例调查或效果检验，不报告教学成效。文末条目用于著录演示，不能据此认定正文论断已获支持；'
                '正式写作时须核验题录、阅读相关内容，并建立文内引用与书目的对应关系。')

    keywords = ['人工智能', '教育应用', '智能教育', '个性化学习', '教育技术']

    sections = [
        {
            'title': '一、引言',
            'content': [
                '近年来，人工智能教育应用可作为课程论文的选题方向。本示例拟讨论的问题是：在具体教学情境中，如何区分工具使用体验与实际学习效果？这一问题仍需以明确的研究对象和已读材料加以细化。',
                '后续研究可选择一种教学应用，先核对相关文献的对象、方法和结论，再设计评价方式。拟开展的比较与调查不作为已经完成的研究报告。'
            ]
        },
        {
            'title': '二、人工智能教育应用的理论基础',
            'content': [
                '理论部分需要说明所选概念如何对应研究问题，而不是仅列出理论名称。正式撰写前，应阅读理论原文或可信解释，记录可引用的段落及其适用条件。',
                '若考虑认知负荷等分析视角，需先明确测量指标与证据来源；本示例不预设某种技术必然改善学习，也不以参考文献题名代替效果证据。'
            ]
        },
    ]

    references = [
        '余胜泉. 人工智能教师的未来角色[J]. 开放教育研究, 2018, 24(1): 16-28.',
        '祝智庭, 彭红超. 智慧教育新发展：从翻转课堂到智慧课堂及智慧学习空间[J]. 开放教育研究, 2016, 22(1): 18-26.',
    ]

    output_path = os.path.join(os.path.dirname(__file__), '..', '示例论文_人工智能在教育中的应用研究.docx')
    output_path = os.path.abspath(output_path)

    return create_paper_document(title, abstract, keywords, sections, references, output_path)


if __name__ == '__main__':
    create_sample_paper()
