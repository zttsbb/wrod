# -*- coding: utf-8 -*-
"""
wrod - 学术论文智能排版工具
主程序入口
"""

import sys
import os
from pathlib import Path
from docx import Document
from rich.console import Console
from rich.panel import Panel
from rich.table import Table

from config import get_template, PaperType, STRUCTURE_ORDER
from formatter import WordFormatter


console = Console()


def print_banner():
    """打印欢迎横幅"""
    console.print(Panel.fit(
        "[bold blue]wrod[/bold blue] - 学术论文智能排版工具\n"
        "[dim]遵循 GB/T 7713.1—2025、GB/T 7714—2025[/dim]",
        border_style="blue"
    ))


def print_report(issues: list, warnings: list, info: list):
    """打印格式校验报告"""
    console.print("\n[bold]📋 格式校验报告[/bold]\n")
    
    if issues:
        console.print("[bold red]❌ 问题清单:[/bold red]")
        for issue in issues:
            console.print(f"  • {issue}")
        console.print()
    
    if warnings:
        console.print("[bold yellow]⚠️  警告:[/bold yellow]")
        for warning in warnings:
            console.print(f"  • {warning}")
        console.print()
    
    if info:
        console.print("[bold green]✅ 信息:[/bold green]")
        for item in info:
            console.print(f"  • {item}")


def format_document(input_path: str, output_path: str, paper_type: str, export_pdf: bool = False):
    """处理文档排版"""
    console.print(f"\n[bold]输入文件:[/bold] {input_path}")
    console.print(f"[bold]论文类型:[/bold] {paper_type}")
    console.print(f"[bold]输出文件:[/bold] {output_path}")
    
    # 加载文档
    try:
        doc = Document(input_path)
    except Exception as e:
        console.print(f"[bold red]错误：无法打开文档 - {e}[/bold red]")
        return False
    
    # 获取模板配置
    config = get_template(paper_type)
    console.print(f"[dim]已加载模板：{config.paper_type.value}[/dim]")
    
    # 创建排版器
    formatter = WordFormatter(doc, config)
    
    # 应用全局样式
    console.print("\n[dim]正在应用全局样式...[/dim]")
    formatter.apply_global_styles()
    
    # 清除手动格式
    console.print("[dim]正在清除手动格式...[/dim]")
    formatter.clear_manual_formatting()
    
    # 自动检测并格式化标题（用于目录生成）
    console.print("[dim]正在检测并格式化标题...[/dim]")
    heading_count = formatter.detect_and_format_headings()
    console.print(f"[dim]✓ 格式化 {heading_count} 个标题[/dim]")
    
    # 分析结构
    console.print("[dim]正在分析文档结构...[/dim]")
    structure = formatter.get_structure()
    
    # 收集报告信息
    issues = structure.get("issues", [])
    warnings = []
    info = [
        f"段落总数：{structure['paragraph_count']}",
        f"检测到标题层级：{len(set(structure['heading_levels']))} 级",
    ]
    
    # 检查行距
    if paper_type == "undergraduate" and structure['paragraph_count'] > 0:
        info.append("行距标准：22pt 固定（本科）")
    elif paper_type == "master":
        info.append("行距标准：24pt 固定（硕士）")
    elif paper_type == "journal":
        info.append("行距标准：1.5 倍行距（期刊）")
    
    # 保存文档
    console.print(f"\n[bold]正在保存...[/bold]")
    try:
        doc.save(output_path)
        console.print(f"[bold green]✓ 排版完成：{output_path}[/bold green]")
    except Exception as e:
        console.print(f"[bold red]错误：保存失败 - {e}[/bold red]")
        return False
    
    # 导出 PDF（如果需要）
    if export_pdf:
        console.print("\n[bold]正在导出 PDF/A...[/bold]")
        try:
            from pdf_export import export_pdf_a
            pdf_path = Path(output_path).with_suffix('.pdf')
            export_pdf_a(output_path, str(pdf_path))
            console.print(f"[bold green]✓ PDF 导出完成：{pdf_path}[/bold green]")
        except ImportError:
            console.print("[yellow]⚠️  PDF 导出模块未安装，跳过[/yellow]")
        except Exception as e:
            console.print(f"[yellow]⚠️  PDF 导出失败：{e}[/yellow]")
    
    # 打印报告
    print_report(issues, warnings, info)
    
    return True


def main():
    """主函数"""
    import argparse
    
    parser = argparse.ArgumentParser(
        description="wrod - 学术论文智能排版工具",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
示例:
  python main.py --template undergraduate input.docx
  python main.py --template master thesis.docx -o formatted.docx
  python main.py --template journal paper.docx --export-pdf
        """
    )
    
    parser.add_argument("input", help="输入 Word 文档路径 (.docx)")
    parser.add_argument(
        "-t", "--template",
        required=True,
        choices=["undergraduate", "master", "journal"],
        help="论文类型：undergraduate(本科) / master(硕士) / journal(期刊)"
    )
    parser.add_argument(
        "-o", "--output",
        help="输出文件路径（默认：input_formatted.docx）"
    )
    parser.add_argument(
        "--export-pdf",
        action="store_true",
        help="同时导出 PDF/A-1a 格式"
    )
    parser.add_argument(
        "--report",
        action="store_true",
        help="仅生成格式校验报告，不修改文档"
    )
    
    args = parser.parse_args()
    
    # 打印横幅
    print_banner()
    
    # 检查输入文件
    if not os.path.exists(args.input):
        console.print(f"[bold red]错误：文件不存在 - {args.input}[/bold red]")
        sys.exit(1)
    
    # 确定输出路径
    if args.output:
        output_path = args.output
    else:
        input_name = Path(args.input).stem
        output_path = f"{input_name}_formatted.docx"
    
    # 执行排版
    success = format_document(
        args.input,
        output_path,
        args.template,
        args.export_pdf
    )
    
    sys.exit(0 if success else 1)


if __name__ == "__main__":
    main()
