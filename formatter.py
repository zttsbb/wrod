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
        
    def format_toc(self):
        """生成目录（需要 Word 内置功能配合）"""
        # 添加目录标题
        p_title = self.doc.add_paragraph("目录")
        self.set_paragraph_style(p_title, "toc_title")
        
        # 目录内容需要通过 Word 的域代码生成
        # 这里添加占位，实际生成需要操作 XML
        self._insert_toc_field()
        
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
            
    def format_heading(self, text: str, level: int):
        """格式化标题"""
        p = self.doc.add_paragraph(text)
        if level == 1:
            self.set_paragraph_style(p, "h1")
        elif level == 2:
            self.set_paragraph_style(p, "h2")
        elif level == 3:
            self.set_paragraph_style(p, "h3")
        return p
        
    def format_body_paragraph(self, text: str):
        """格式化正文段落"""
        p = self.doc.add_paragraph(text)
        self.set_paragraph_style(p, "body")
        return p
        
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
