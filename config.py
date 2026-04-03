# -*- coding: utf-8 -*-
"""
wrod 排版配置中心
遵循 GB/T 7713.1—2025、GB/T 7714—2025、GB/T 3179—2009
"""

from dataclasses import dataclass, field
from typing import Dict, List, Optional
from enum import Enum


class PaperType(Enum):
    """论文类型"""
    UNDERGRADUATE = "undergraduate"  # 本科
    MASTER = "master"                 # 硕士
    JOURNAL = "journal"               # 期刊


@dataclass
class PageSetup:
    """页面设置（单位：cm，除非特别说明）"""
    # A4 纸张
    paper_width: float = 21.0
    paper_height: float = 29.7
    
    # 页边距
    margin_top: float = 2.5
    margin_bottom: float = 2.5
    margin_left: float = 3.0   # 装订线侧
    margin_right: float = 2.5
    
    # 页眉页脚距离
    header_distance: float = 2.0
    footer_distance: float = 1.75
    
    # 装订
    binding: str = "left"      # 左侧装订
    double_sided: bool = False # 双面打印


@dataclass
class FontConfig:
    """字体配置"""
    # 中文字体
    font_title_cn: str = "黑体"
    font_body_cn: str = "宋体"
    font_caption_cn: str = "宋体"
    
    # 英文/数字字体
    font_latin: str = "Times New Roman"
    
    # 禁止的字体（非学术格式）
    forbidden_fonts: List[str] = field(default_factory=lambda: [
        "艺术字", "Comic Sans", "Papyrus", "Impact"
    ])


@dataclass
class BodyTextConfig:
    """正文基础配置"""
    font_size_pt: float = 12.0  # 小四 = 12pt
    line_spacing_pt: float = 22.0  # 本科固定行距
    first_line_indent: int = 2   # 首行缩进 2 字符
    alignment: str = "justify"   # 两端对齐


@dataclass
class HeadingConfig:
    """标题配置（字号单位：pt）"""
    # 一级标题
    h1_size: float = 16.0       # 三号
    h1_font: str = "黑体"
    h1_align: str = "center"
    h1_spacing_before: float = 0.0
    h1_spacing_after: float = 0.0
    
    # 二级标题
    h2_size: float = 15.0       # 小三
    h2_font: str = "黑体"
    h2_align: str = "left"
    h2_spacing_before: float = 0.0
    h2_spacing_after: float = 0.0
    
    # 三级标题
    h3_size: float = 14.0       # 四号
    h3_font: str = "黑体"
    h3_align: str = "left"
    h3_spacing_before: float = 0.0
    h3_spacing_after: float = 0.0


@dataclass
class CoverConfig:
    """封面配置"""
    title_size: float = 22.0     # 二号
    title_font: str = "黑体"
    info_size: float = 16.0      # 小三
    info_font: str = "宋体"


@dataclass
class AbstractConfig:
    """摘要配置"""
    title_size: float = 16.0     # 三号
    title_font: str = "黑体"
    body_size: float = 12.0      # 小四
    body_font: str = "宋体"
    line_spacing: float = 1.5    # 1.5 倍行距
    word_count_min: int = 300    # 本科最少字数
    word_count_max: int = 500    # 本科最多字数
    keywords_min: int = 3        # 关键词最少
    keywords_max: int = 5        # 关键词最多


@dataclass
class TOCConfig:
    """目录配置"""
    title_size: float = 16.0     # 三号
    title_font: str = "黑体"
    level1_size: float = 15.0    # 小三
    level1_font: str = "黑体"
    level2_size: float = 14.0    # 四号
    level2_font: str = "黑体"
    level3_size: float = 12.0    # 小四
    level3_font: str = "宋体"
    leader: str = "dot"          # 点引线


@dataclass
class ReferenceConfig:
    """参考文献配置（GB/T 7714-2025）"""
    title_size: float = 16.0     # 三号
    title_font: str = "黑体"
    body_size: float = 12.0      # 小四
    body_font: str = "宋体"
    line_spacing: float = 1.5
    hanging_indent: int = 2      # 悬挂缩进 2 字符
    min_count_master: int = 30   # 硕士最少篇数
    foreign_ratio_min: float = 0.3  # 外文最少占比


@dataclass
class FigureTableConfig:
    """图表配置"""
    # 图
    figure_caption_font: str = "黑体"
    figure_caption_size: float = 12.0  # 小四
    figure_caption_prefix: str = "图"
    figure_dpi_min: int = 300
    
    # 表
    table_caption_font: str = "黑体"
    table_caption_size: float = 12.0   # 小四
    table_caption_prefix: str = "表"
    table_header_font: str = "黑体"
    table_header_size: float = 9.0     # 小五
    table_body_font: str = "宋体"
    table_body_size: float = 9.0       # 小五
    table_line_spacing: float = 1.0    # 单倍行距


@dataclass
class EquationConfig:
    """公式配置"""
    font_size: float = 10.5      # 10.5pt
    font_family: str = "Times New Roman"
    spacing_before: float = 0.5  # 行
    spacing_after: float = 0.5   # 行


@dataclass
class PageNumberConfig:
    """页码配置"""
    # 前置部分（封面 - 目录）
    front_format: str = "roman"  # 罗马数字
    front_position: str = "bottom-center"
    
    # 正文及之后
    body_format: str = "arabic"  # 阿拉伯数字
    body_position: str = "bottom-center"
    body_start: int = 1


@dataclass
class HeaderFooterConfig:
    """页眉页脚配置"""
    font: str = "宋体"
    font_size: float = 9.0       # 小五
    odd_page_right: str = "title"    # 奇数页右放论文题目
    even_page_left: str = "school"   # 偶数页左放学校/学院


@dataclass
class JournalConfig:
    """期刊论文特殊配置"""
    # 页面
    margin_top: float = 2.0
    margin_bottom: float = 2.0
    margin_left: float = 2.5
    margin_right: float = 2.5
    
    # 布局
    columns: int = 1           # 默认单栏，可切换双栏
    column_spacing: float = 2.0
    
    # 标题
    title_size: float = 18.0   # 小二
    title_spacing_before: float = 1.5  # 行
    title_spacing_after: float = 1.0   # 行
    
    # 作者
    author_size: float = 12.0  # 小四
    author_unit_size: float = 10.5  # 小五
    
    # 摘要
    abstract_min: int = 200
    abstract_max: int = 300
    
    # 图表尺寸
    figure_width_max: float = 15.0  # cm


@dataclass
class TemplateConfig:
    """完整模板配置"""
    paper_type: PaperType
    page: PageSetup
    font: FontConfig
    body: BodyTextConfig
    heading: HeadingConfig
    cover: CoverConfig
    abstract: AbstractConfig
    toc: TOCConfig
    reference: ReferenceConfig
    figure_table: FigureTableConfig
    equation: EquationConfig
    page_number: PageNumberConfig
    header_footer: HeaderFooterConfig
    journal: Optional[JournalConfig] = None


def get_template(paper_type: str) -> TemplateConfig:
    """获取指定类型的模板配置"""
    pt = PaperType(paper_type)
    
    # 基础配置
    page = PageSetup()
    font = FontConfig()
    heading = HeadingConfig()
    journal = None  # 默认无期刊配置
    
    # 根据论文类型调整
    if pt == PaperType.UNDERGRADUATE:
        body = BodyTextConfig(line_spacing_pt=22.0)
        abstract = AbstractConfig(word_count_min=300, word_count_max=500)
    elif pt == PaperType.MASTER:
        body = BodyTextConfig(line_spacing_pt=24.0)
        abstract = AbstractConfig(word_count_min=800, word_count_max=1500)
        heading.h1_spacing_before = 2.0  # 段前 2 行
        heading.h1_spacing_after = 1.5   # 段后 1.5 行
    elif pt == PaperType.JOURNAL:
        body = BodyTextConfig(line_spacing_pt=18.0)  # 1.5 倍
        page = PageSetup(
            margin_top=2.0, margin_bottom=2.0,
            margin_left=2.5, margin_right=2.5
        )
        journal = JournalConfig()
        return TemplateConfig(
            paper_type=pt, page=page, font=font, body=body,
            heading=heading, cover=CoverConfig(), abstract=AbstractConfig(),
            toc=TOCConfig(), reference=ReferenceConfig(),
            figure_table=FigureTableConfig(), equation=EquationConfig(),
            page_number=PageNumberConfig(), header_footer=HeaderFooterConfig(),
            journal=journal
        )
    else:
        body = BodyTextConfig()
        abstract = AbstractConfig()
    
    return TemplateConfig(
        paper_type=pt, page=page, font=font, body=body,
        heading=heading, cover=CoverConfig(), abstract=abstract,
        toc=TOCConfig(), reference=ReferenceConfig(),
        figure_table=FigureTableConfig(), equation=EquationConfig(),
        page_number=PageNumberConfig(), header_footer=HeaderFooterConfig(),
        journal=journal
    )


# 论文结构顺序（必须）
STRUCTURE_ORDER = {
    PaperType.UNDERGRADUATE: [
        "cover",           # 封面
        "declaration",     # 原创性声明&授权书
        "abstract_cn",     # 中文摘要
        "abstract_en",     # 英文摘要
        "toc",             # 目录
        "body",            # 正文
        "references",      # 参考文献
        "appendix",        # 附录（可选）
        "acknowledgements" # 致谢（可选）
    ],
    PaperType.MASTER: [
        "cover",
        "declaration",
        "abstract_cn",
        "abstract_en",
        "nomenclature",    # 符号说明/缩略词表（硕士新增）
        "toc",
        "body",
        "references",
        "appendix",
        "acknowledgements"
    ],
    PaperType.JOURNAL: [
        "title",           # 标题
        "authors",         # 作者署名
        "affiliations",    # 作者单位
        "abstract_cn",     # 中文摘要
        "keywords_cn",     # 中文关键词
        "abstract_en",     # 英文摘要
        "keywords_en",     # 英文关键词
        "body",
        "references"
    ]
}
