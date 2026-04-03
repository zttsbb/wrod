# -*- coding: utf-8 -*-
"""
核心排版引擎
负责应用模板、格式化文档各部分
"""

from docx import Document
from docx.shared import Pt, Cm, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from typing import Optional
import re

from config import TemplateConfig, PaperType, STRUCTURE_ORDER


class WordFormatter:
    """Word 文档排版器"""
    
    def __init__(self, doc: Document, config: TemplateConfig):
        self.doc = doc
        self.config = config
        
    def apply_global_styles(self):
        """应用全局样式"""
        # 页面设置
        section = self.doc.sections[0] if self.doc.sections else self.doc.add_section()
        section.page_width = Cm(self.config.page.paper_width)
        section.page_height = Cm(self.config.page.paper_height)
        section.top_margin = Cm(self.config.page.margin_top)
        section.bottom_margin = Cm(self.config.page.margin_bottom)
        section.left_margin = Cm(self.config.page.margin_left)
        section.right_margin = Cm(self.config.page.margin_right)
        section.header_distance = Cm(self.config.page.header_distance)
        section.footer_distance = Cm(self.config.page.footer_distance)
        
        # 如果是期刊论文，应用特殊设置
        if self.config.journal:
            if self.config.journal.columns == 2:
                # 双栏排版
                section.page_width = Cm(21.0)
                # 需要设置分栏（python-docx 有限制，可能需要 XML 级别操作）
        
    def set_paragraph_style(self, paragraph, style_type: str, is_title: bool = False):
        """设置段落样式"""
        cfg = self.config
        
        if style_type == "body":
            # 正文样式
            self._set_font(paragraph, cfg.font.font_body_cn, cfg.font.font_latin, cfg.body.font_size_pt)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            paragraph.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            paragraph.line_spacing = Pt(cfg.body.line_spacing_pt)
            paragraph.first_line_indent = Pt(cfg.body.font_size_pt * cfg.body.first_line_indent)
            
        elif style_type == "h1":
            self._set_font(paragraph, cfg.heading.h1_font, cfg.font.font_latin, cfg.heading.h1_size)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER if cfg.heading.h1_align == "center" else WD_ALIGN_PARAGRAPH.LEFT
            if cfg.heading.h1_spacing_before > 0:
                paragraph.space_before = Pt(cfg.heading.h1_size * cfg.heading.h1_spacing_before)
            if cfg.heading.h1_spacing_after > 0:
                paragraph.space_after = Pt(cfg.heading.h1_size * cfg.heading.h1_spacing_after)
                
        elif style_type == "h2":
            self._set_font(paragraph, cfg.heading.h2_font, cfg.font.font_latin, cfg.heading.h2_size)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
            
        elif style_type == "h3":
            self._set_font(paragraph, cfg.heading.h3_font, cfg.font.font_latin, cfg.heading.h3_size)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
            
        elif style_type == "cover_title":
            self._set_font(paragraph, cfg.cover.title_font, cfg.font.font_latin, cfg.cover.title_size)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
        elif style_type == "cover_info":
            self._set_font(paragraph, cfg.cover.info_font, cfg.font.font_latin, cfg.cover.info_size)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
        elif style_type == "abstract_title":
            self._set_font(paragraph, cfg.abstract.title_font, cfg.font.font_latin, cfg.abstract.title_size)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
        elif style_type == "abstract_body":
            self._set_font(paragraph, cfg.abstract.body_font, cfg.font.font_latin, cfg.abstract.body_size)
            paragraph.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
            
        elif style_type == "toc_title":
            self._set_font(paragraph, cfg.toc.title_font, cfg.font.font_latin, cfg.toc.title_size)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
        elif style_type == "reference_title":
            self._set_font(paragraph, cfg.reference.title_font, cfg.font.font_latin, cfg.reference.title_size)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
        elif style_type == "reference_body":
            self._set_font(paragraph, cfg.reference.body_font, cfg.font.font_latin, cfg.reference.body_size)
            paragraph.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
            # 悬挂缩进
            paragraph.left_indent = Pt(cfg.reference.body_size * cfg.reference.hanging_indent)
            paragraph.first_line_indent = Pt(-cfg.reference.body_size * cfg.reference.hanging_indent)
            
        elif style_type == "figure_caption":
            self._set_font(paragraph, cfg.figure_table.figure_caption_font, cfg.font.font_latin, cfg.figure_table.figure_caption_size)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
        elif style_type == "table_caption":
            self._set_font(paragraph, cfg.figure_table.table_caption_font, cfg.font.font_latin, cfg.figure_table.table_caption_size)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
        elif style_type == "page_number":
            self._set_font(paragraph, cfg.header_footer.font, cfg.font.font_latin, cfg.header_footer.font_size)
            
    def _set_font(self, paragraph, font_cn: str, font_latin: str, size_pt: float):
        """设置中英文字体"""
        for run in paragraph.runs:
            run.font.name = font_latin
            run.font.size = Pt(size_pt)
            # 中文字体设置需要操作 XML
            run._element.rPr.rFonts.set(qn('w:eastAsia'), font_cn)
            run._element.rPr.rFonts.set(qn('w:ascii'), font_latin)
            run._element.rPr.rFonts.set(qn('w:hAnsi'), font_latin)
            
    def format_cover(self, title: str, info_lines: list):
        """格式化封面"""
        # 标题
        p_title = self.doc.add_paragraph()
        p_title.add_run(title)
        self.set_paragraph_style(p_title, "cover_title")
        
        # 空几行
        self.doc.add_paragraph()
        self.doc.add_paragraph()
        
        # 信息行（学院、专业、作者等）
        for line in info_lines:
            p_info = self.doc.add_paragraph(line)
            self.set_paragraph_style(p_info, "cover_info")
            self.doc.add_paragraph()  # 间隔
            
    def format_abstract(self, content: str, keywords: list, is_english: bool = False):
        """格式化摘要"""
        # 标题
        p_title = self.doc.add_paragraph("摘要" if not is_english else "ABSTRACT")
        self.set_paragraph_style(p_title, "abstract_title")
        
        # 摘要内容
        p_content = self.doc.add_paragraph(content)
        self.set_paragraph_style(p_content, "abstract_body")
        
        # 关键词
        keyword_prefix = "关键词：" if not is_english else "Keywords: "
        keywords_str = keyword_prefix + "; ".join(keywords) if not is_english else keyword_prefix + "; ".join(keywords)
        p_keywords = self.doc.add_paragraph(keywords_str)
        self.set_paragraph_style(p_keywords, "abstract_body")
        
    def format_toc(self, insert_after_paragraph=None):
        """
        生成目录
        
        Args:
            insert_after_paragraph: 在哪个段落后插入（用于定位目录位置）
        """
        # 如果指定了位置，在之后插入
        if insert_after_paragraph:
            # 找到该段落并在此后插入
            found = False
            for para in self.doc.paragraphs:
                if para == insert_after_paragraph:
                    found = True
                    break
            if not found:
                # 没找到就添加到文档末尾
                p_title = self.doc.add_paragraph("目录")
        else:
            p_title = self.doc.add_paragraph("目录")
        
        self.set_paragraph_style(p_title, "toc_title")
        
        # 插入目录域代码
        self._insert_toc_field(p_title)
        
        return p_title
    
    def _insert_toc_field(self, title_paragraph):
        """
        在目录标题后插入目录域代码
        
        目录会在 Word 中自动更新时生成
        """
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
        
        # 添加一个新段落用于放置目录域
        toc_paragraph = self.doc.add_paragraph()
        
        # 创建目录域代码
        # TOC \o "1-3" : 提取 1-3 级标题
        # \h : 超链接
        # \z : 隐藏页码
        # \u : 使用应用样式
        fldChar_begin = OxmlElement('w:fldChar')
        fldChar_begin.set(qn('w:fldCharType'), 'begin')
        
        instrText = OxmlElement('w:instrText')
        instrText.text = ' TOC \\o "1-3" \\h \\z \\u '
        
        fldChar_end = OxmlElement('w:fldChar')
        fldChar_end.set(qn('w:fldCharType'), 'end')
        
        # 构建 XML
        r = toc_paragraph.add_run()
        r._element.append(fldChar_begin)
        r._element.append(instrText)
        r._element.append(fldChar_end)
        
        # 添加说明文字（在 Word 中右键更新域后会消失）
        toc_paragraph.add_run("\n[右键此区域 → 更新域 → 更新整个目录]")
        
    def _insert_toc_field(self):
        """插入目录域代码"""
        # 使用 python-docx 的 low-level API 插入 TOC 域
        from docx.oxml.ns import qn
        from docx.oxml import OxmlElement
        
        p = self.doc.add_paragraph()
        r = p.add_run()
        
        # 创建域代码
        fldChar = OxmlElement('w:fldChar')
        fldChar.set(qn('w:fldCharType'), 'begin')
        r._element.append(fldChar)
        
        instrText = OxmlElement('w:instrText')
        instrText.text = ' TOC \\o "1-3" \\h \\z \\u '
        r._element.append(instrText)
        
        fldChar2 = OxmlElement('w:fldChar')
        fldChar2.set(qn('w:fldCharType'), 'end')
        r._element.append(fldChar2)
        
    def format_references(self, references: list):
        """格式化参考文献"""
        # 标题
        p_title = self.doc.add_paragraph("参考文献")
        self.set_paragraph_style(p_title, "reference_title")
        
        # 参考文献列表
        for ref in references:
            p = self.doc.add_paragraph(ref)
            self.set_paragraph_style(p, "reference_body")
            
    def format_heading(self, text: str, level: int, paragraph=None):
        """
        格式化标题
        
        Args:
            text: 标题文本
            level: 标题级别（1/2/3）
            paragraph: 现有段落（如果为 None 则新建）
        """
        if paragraph is None:
            p = self.doc.add_paragraph(text)
        else:
            p = paragraph
            p.text = text
        
        # 应用 Word 内置标题样式（用于目录生成）
        if level == 1:
            try:
                p.style = self.doc.styles['Heading 1']
            except KeyError:
                # 如果没有内置样式，使用自定义样式
                self.set_paragraph_style(p, "h1")
                p.style = 'Heading 1'
        elif level == 2:
            try:
                p.style = self.doc.styles['Heading 2']
            except KeyError:
                self.set_paragraph_style(p, "h2")
                p.style = 'Heading 2'
        elif level == 3:
            try:
                p.style = self.doc.styles['Heading 3']
            except KeyError:
                self.set_paragraph_style(p, "h3")
                p.style = 'Heading 3'
        
        # 确保格式正确
        self.set_paragraph_style(p, f"h{level}")
        return p
        
    def format_body_paragraph(self, text: str):
        """格式化正文段落"""
        p = self.doc.add_paragraph(text)
        self.set_paragraph_style(p, "body")
        return p
        
    def detect_and_format_headings(self):
        """
        自动检测文档中的标题并应用样式
        这样 Word 才能自动生成目录
        """
        heading_patterns = [
            # 一级标题：第 X 章、第 X 节
            (r'^第 [一二三四五六七八九十百]+[章编]', 1),
            # 一级标题：1. XXX（单独一行且后面没有小数点）
            (r'^\d+\s+[^.．.]*$', 1),
            # 二级标题：1.1、1.1.1、一、
            (r'^[\d 一二三四五六七八九十]+[、.．．]\s*[^.．.]', 2),
            # 三级标题：1.1.1、(1)
            (r'^(\d+\.\d+\.\d+|\(\d+\))', 3),
            # 特殊章节：摘要、Abstract、参考文献、致谢等
            (r'^(摘要|ABSTRACT|Abstract|参考文献 | 致谢|Acknowledgements|附录|Appendix|目录|Contents)$', 1),
        ]
        
        formatted_count = 0
        
        for para in self.doc.paragraphs:
            text = para.text.strip()
            if not text:
                continue
            
            # 检查是否匹配标题模式
            for pattern, level in heading_patterns:
                if re.match(pattern, text):
                    # 检查是否已经是标题样式
                    style_name = str(para.style.name) if para.style else ""
                    if not style_name.startswith('Heading'):
                        self.format_heading(text, level, paragraph=para)
                        formatted_count += 1
                    break
        
        return formatted_count
        
    def clear_manual_formatting(self):
        """清除手动格式，应用标准样式"""
        for para in self.doc.paragraphs:
            # 检测并清除非标准字体
            for run in para.runs:
                if run.font.name in self.config.font.forbidden_fonts:
                    run.font.name = self.config.font.font_latin
                    run._element.rPr.rFonts.set(qn('w:eastAsia'), self.config.font.font_body_cn)
                    
    def get_structure(self) -> dict:
        """分析文档结构"""
        structure = {
            "has_cover": False,
            "has_abstract_cn": False,
            "has_abstract_en": False,
            "has_toc": False,
            "has_body": False,
            "has_references": False,
            "heading_levels": [],
            "paragraph_count": 0,
            "issues": []
        }
        
        for para in self.doc.paragraphs:
            text = para.text.strip()
            structure["paragraph_count"] += 1
            
            # 检测章节
            if text in ["摘要", "ABSTRACT"]:
                structure["has_abstract_cn" if text == "摘要" else "has_abstract_en"] = True
            elif text == "目录":
                structure["has_toc"] = True
            elif text == "参考文献":
                structure["has_references"] = True
                
            # 检测标题级别
            if re.match(r'^第 [一二三四五六七八九十]+章', text):
                structure["heading_levels"].append(1)
            elif re.match(r'^[一二三四五六七八九十]+[、.．]', text):
                structure["heading_levels"].append(2)
            elif re.match(r'^\d+[.．．]', text):
                structure["heading_levels"].append(3)
                
        # 检查结构完整性
        expected = STRUCTURE_ORDER.get(self.config.paper_type, [])
        if "abstract_cn" in expected and not structure["has_abstract_cn"]:
            structure["issues"].append("缺少中文摘要")
        if "abstract_en" in expected and not structure["has_abstract_en"]:
            structure["issues"].append("缺少英文摘要")
        if "toc" in expected and not structure["has_toc"]:
            structure["issues"].append("缺少目录")
        if "references" in expected and not structure["has_references"]:
            structure["issues"].append("缺少参考文献")
            
        return structure
