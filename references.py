# -*- coding: utf-8 -*-
"""
参考文献处理模块
遵循 GB/T 7714-2025《参考文献著录规则》
"""

import re
from typing import List, Dict, Optional
from dataclasses import dataclass
from enum import Enum


class ReferenceType(Enum):
    """参考文献类型"""
    JOURNAL = "J"      # 期刊
    BOOK = "M"         # 专著
    THESIS = "D"       # 学位论文
    CONFERENCE = "C"   # 会议
    REPORT = "R"       # 报告
    STANDARD = "S"     # 标准
    PATENT = "P"       # 专利
    WEB = "EB"         # 电子资源
    OTHER = "Z"        # 其他


@dataclass
class Reference:
    """参考文献数据"""
    authors: List[str]           # 作者列表
    title: str                   # 标题
    ref_type: ReferenceType      # 文献类型
    journal: Optional[str] = None     # 期刊名（期刊文献）
    year: Optional[str] = None        # 年份
    volume: Optional[str] = None      # 卷号
    issue: Optional[str] = None       # 期号
    pages: Optional[str] = None       # 页码
    publisher: Optional[str] = None   # 出版社（图书）
    location: Optional[str] = None    # 出版地（图书）
    doi: Optional[str] = None         # DOI
    url: Optional[str] = None         # URL（电子资源）
    cited_date: Optional[str] = None  # 引用日期（电子资源）


class ReferenceFormatter:
    """参考文献格式化器"""
    
    def __init__(self, style: str = "gb7714-2025"):
        self.style = style
        
    def parse_bibtex(self, bibtex_str: str) -> List[Reference]:
        """解析 BibTeX 格式"""
        references = []
        
        # 简化的 BibTeX 解析（生产环境建议使用 bibtexparser）
        entries = re.findall(r'@\w+\{([^}]+)\}', bibtex_str, re.DOTALL)
        
        for entry in entries:
            ref = self._parse_bibtex_entry(entry)
            if ref:
                references.append(ref)
                
        return references
    
    def _parse_bibtex_entry(self, entry: str) -> Optional[Reference]:
        """解析单个 BibTeX 条目"""
        # 提取字段
        fields = {}
        for match in re.finditer(r'(\w+)\s*=\s*[{"]([^{}"]+)[}"]', entry):
            fields[match.group(1)] = match.group(2)
        
        # 确定文献类型
        type_map = {
            'article': ReferenceType.JOURNAL,
            'book': ReferenceType.BOOK,
            'inproceedings': ReferenceType.CONFERENCE,
            'phdthesis': ReferenceType.THESIS,
            'mastersthesis': ReferenceType.THESIS,
            'techreport': ReferenceType.REPORT,
            'online': ReferenceType.WEB,
        }
        
        # 获取类型（从 entry 开头）
        entry_type = entry.split('{')[0].strip().lower()
        ref_type = type_map.get(entry_type, ReferenceType.OTHER)
        
        # 解析作者
        authors = []
        if 'author' in fields:
            authors = [a.strip() for a in fields['author'].split(' and ')]
        
        return Reference(
            authors=authors,
            title=fields.get('title', ''),
            ref_type=ref_type,
            journal=fields.get('journal'),
            year=fields.get('year'),
            volume=fields.get('volume'),
            pages=fields.get('pages'),
            doi=fields.get('doi'),
            url=fields.get('url'),
            publisher=fields.get('publisher'),
            location=fields.get('address'),
        )
    
    def format_reference(self, ref: Reference, index: int) -> str:
        """格式化单条参考文献（GB/T 7714-2025）"""
        # 作者列表处理
        authors_str = self._format_authors(ref.authors)
        
        # 根据类型格式化
        if ref.ref_type == ReferenceType.JOURNAL:
            formatted = self._format_journal(ref, authors_str, index)
        elif ref.ref_type == ReferenceType.BOOK:
            formatted = self._format_book(ref, authors_str, index)
        elif ref.ref_type == ReferenceType.THESIS:
            formatted = self._format_thesis(ref, authors_str, index)
        elif ref.ref_type == ReferenceType.CONFERENCE:
            formatted = self._format_conference(ref, authors_str, index)
        elif ref.ref_type == ReferenceType.WEB:
            formatted = self._format_web(ref, authors_str, index)
        else:
            formatted = self._format_other(ref, authors_str, index)
        
        return formatted
    
    def _format_authors(self, authors: List[str]) -> str:
        """格式化作者列表"""
        if not authors:
            return ""
        
        # 超过 3 人，只列前 3 人 + "等"
        if len(authors) > 3:
            return ", ".join(authors[:3]) + ", 等"
        else:
            return ", ".join(authors)
    
    def _format_journal(self, ref: Reference, authors: str, index: int) -> str:
        """格式化期刊文献"""
        parts = [f"[{index}] {authors}"]
        parts.append(f"{ref.title}[J].")
        
        if ref.journal:
            parts.append(ref.journal)
        
        if ref.year:
            parts.append(f"{ref.year}")
        
        if ref.volume:
            parts.append(f"{ref.volume}")
            if ref.issue:
                parts[-1] += f"({ref.issue})"
        
        if ref.pages:
            parts[-1] += f": {ref.pages}"
        
        if ref.doi:
            parts.append(f"DOI:{ref.doi}")
        
        return " ".join(parts)
    
    def _format_book(self, ref: Reference, authors: str, index: int) -> str:
        """格式化图书"""
        parts = [f"[{index}] {authors}"]
        parts.append(f"{ref.title}[M].")
        
        if ref.location:
            parts.append(f"{ref.location}:")
        
        if ref.publisher:
            parts.append(ref.publisher)
        
        if ref.year:
            parts.append(f"{ref.year}")
        
        if ref.pages:
            parts.append(f": {ref.pages}")
        
        return " ".join(parts)
    
    def _format_thesis(self, ref: Reference, authors: str, index: int) -> str:
        """格式化学位论文"""
        parts = [f"[{index}] {authors}"]
        parts.append(f"{ref.title}[D].")
        
        if ref.location:
            parts.append(ref.location)
        
        if ref.publisher:  # 学校
            parts.append(ref.publisher)
        
        if ref.year:
            parts.append(f"{ref.year}")
        
        return " ".join(parts)
    
    def _format_conference(self, ref: Reference, authors: str, index: int) -> str:
        """格式化会议论文"""
        parts = [f"[{index}] {authors}"]
        parts.append(f"{ref.title}[C]//")
        
        if ref.journal:  # 会议录名称
            parts.append(ref.journal)
        
        if ref.location:
            parts.append(f". {ref.location}")
        
        if ref.publisher:
            parts.append(f": {ref.publisher}")
        
        if ref.year:
            parts.append(f", {ref.year}")
        
        if ref.pages:
            parts.append(f": {ref.pages}")
        
        return " ".join(parts)
    
    def _format_web(self, ref: Reference, authors: str, index: int) -> str:
        """格式化电子资源"""
        parts = [f"[{index}] {authors}"]
        parts.append(f"{ref.title}[EB/OL].")
        
        if ref.url:
            parts.append(f"({ref.url})")
        
        if ref.cited_date:
            parts.append(f"[{ref.cited_date}]")
        
        return " ".join(parts)
    
    def _format_other(self, ref: Reference, authors: str, index: int) -> str:
        """格式化其他类型"""
        parts = [f"[{index}] {authors}"]
        parts.append(f"{ref.title}[Z].")
        
        if ref.year:
            parts.append(f"{ref.year}")
        
        return " ".join(parts)
    
    def format_list(self, references: List[Reference], sort_by: str = "order") -> List[str]:
        """格式化参考文献列表"""
        formatted = []
        
        for i, ref in enumerate(references, 1):
            formatted.append(self.format_reference(ref, i))
        
        # 排序
        if sort_by == "alphabetical":
            formatted.sort()
        
        return formatted


def validate_references(references: List[str], paper_type: str) -> Dict:
    """
    验证参考文献
    返回：{
        "count": 总数,
        "issues": 问题列表,
        "warnings": 警告列表,
        "foreign_count": 外文文献数,
        "foreign_ratio": 外文占比
    }
    """
    result = {
        "count": len(references),
        "issues": [],
        "warnings": [],
        "foreign_count": 0,
        "foreign_ratio": 0.0
    }
    
    # 检测外文文献（简单判断：包含英文字母）
    for ref in references:
        if re.search(r'[A-Za-z]', ref):
            result["foreign_count"] += 1
    
    if result["count"] > 0:
        result["foreign_ratio"] = result["foreign_count"] / result["count"]
    
    # 硕士论文检查
    if paper_type == "master":
        if result["count"] < 30:
            result["issues"].append(f"参考文献数量不足（{result['count']}篇，要求≥30 篇）")
        if result["foreign_ratio"] < 0.3:
            result["issues"].append(
                f"外文文献占比不足（{result['foreign_ratio']:.1%}，要求≥30%）"
            )
    
    # 通用检查
    if result["count"] == 0:
        result["issues"].append("缺少参考文献")
    
    return result
