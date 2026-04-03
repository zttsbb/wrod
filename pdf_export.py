# -*- coding: utf-8 -*-
"""
PDF 导出模块
导出 PDF/A-1a 格式（字体全嵌入、长期可读）
"""

import os
import tempfile
from pathlib import Path
from typing import Optional


def export_pdf_a(docx_path: str, pdf_path: str, compliance: str = "PDF/A-1a") -> bool:
    """
    将 Word 文档导出为 PDF/A 格式
    
    Args:
        docx_path: 输入 Word 文档路径
        pdf_path: 输出 PDF 路径
        compliance: PDF/A 合规级别（PDF/A-1a, PDF/A-2b, PDF/A-3b）
    
    Returns:
        bool: 是否成功
    """
    try:
        # 方法 1：使用 LibreOffice（跨平台，免费）
        if has_libreoffice():
            return export_with_libreoffice(docx_path, pdf_path)
        
        # 方法 2：使用 Word COM 接口（仅 Windows）
        if os.name == 'nt':
            return export_with_word(docx_path, pdf_path)
        
        # 方法 3：使用报告库（备用方案）
        return export_with_reportlab(docx_path, pdf_path)
        
    except Exception as e:
        print(f"PDF 导出失败：{e}")
        return False


def has_libreoffice() -> bool:
    """检查是否安装 LibreOffice"""
    import shutil
    return shutil.which('soffice') is not None


def export_with_libreoffice(docx_path: str, pdf_path: str) -> bool:
    """使用 LibreOffice 导出 PDF"""
    import subprocess
    
    docx_path = os.path.abspath(docx_path)
    output_dir = os.path.dirname(pdf_path) or '.'
    
    cmd = [
        'soffice',
        '--headless',
        '--convert-to', 'pdf:PDF_A',
        '--outdir', output_dir,
        docx_path
    ]
    
    result = subprocess.run(cmd, capture_output=True, text=True)
    
    if result.returncode != 0:
        print(f"LibreOffice 导出失败：{result.stderr}")
        return False
    
    # 检查输出文件
    expected_pdf = os.path.join(output_dir, Path(docx_path).stem + '.pdf')
    if os.path.exists(expected_pdf):
        # 重命名为目标路径
        if expected_pdf != pdf_path:
            os.rename(expected_pdf, pdf_path)
        return True
    
    return False


def export_with_word(docx_path: str, pdf_path: str) -> bool:
    """使用 Microsoft Word COM 接口导出（仅 Windows）"""
    try:
        import win32com.client
        
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        
        doc = word.Documents.Open(os.path.abspath(docx_path))
        
        # 保存为 PDF
        doc.SaveAs2(
            FileName=os.path.abspath(pdf_path),
            FileFormat=17,  # wdFormatPDF
            CreatePDF=1,    # 标准发布
            DocStructureTags=True,
            BitmapMissingFonts=True,
            UseISO19005_1=True  # PDF/A-1a
        )
        
        doc.Close()
        word.Quit()
        
        return True
        
    except ImportError:
        print("未安装 pywin32，无法使用 Word 导出")
        return False
    except Exception as e:
        print(f"Word 导出失败：{e}")
        return False


def export_with_reportlab(docx_path: str, pdf_path: str) -> bool:
    """
    使用 reportlab 导出 PDF（备用方案，功能有限）
    注意：此方法会丢失部分格式，仅作为最后备选
    """
    try:
        from docx import Document
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.units import cm
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
        
        # 注册中文字体（需要系统中有字体文件）
        # 实际使用需要指定字体路径
        # pdfmetrics.registerFont(TTFont('SimSun', 'simsun.ttf'))
        
        doc = Document(docx_path)
        
        # 创建 PDF 文档
        pdf_doc = SimpleDocTemplate(
            pdf_path,
            pagesize=A4,
            rightMargin=2.5*cm,
            leftMargin=3.0*cm,
            topMargin=2.5*cm,
            bottomMargin=2.5*cm
        )
        
        styles = getSampleStyleSheet()
        story = []
        
        for para in doc.paragraphs:
            text = para.text
            if text:
                # 简单文本输出（丢失格式）
                story.append(Paragraph(text, styles['Normal']))
                story.append(Spacer(1, 0.2*cm))
        
        pdf_doc.build(story)
        return True
        
    except ImportError:
        print("未安装 reportlab")
        return False
    except Exception as e:
        print(f"reportlab 导出失败：{e}")
        return False


def validate_pdf_a(pdf_path: str) -> dict:
    """
    验证 PDF/A 合规性
    返回：{
        "is_valid": bool,
        "version": str,
        "issues": list
    }
    """
    result = {
        "is_valid": False,
        "version": "unknown",
        "issues": []
    }
    
    try:
        import pikepdf
        
        pdf = pikepdf.open(pdf_path)
        metadata = pdf.docinfo
        
        # 检查 PDF/A 标记
        if '/GTS_PDFXVersion' in metadata:
            result["version"] = str(metadata['/GTS_PDFXVersion'])
            result["is_valid"] = True
        
        # 检查字体嵌入
        fonts_embedded = 0
        fonts_total = 0
        
        for page in pdf.pages:
            if '/Resources' in page.obj:
                resources = page.obj['/Resources']
                if '/Font' in resources:
                    fonts = resources['/Font']
                    for font_id in fonts:
                        fonts_total += 1
                        font = fonts[font_id]
                        if '/FontDescriptor' in font:
                            descriptor = font['/FontDescriptor']
                            if '/FontFile' in descriptor or '/FontFile2' in descriptor or '/FontFile3' in descriptor:
                                fonts_embedded += 1
        
        if fonts_total > 0 and fonts_embedded < fonts_total:
            result["issues"].append(f"部分字体未嵌入：{fonts_embedded}/{fonts_total}")
        
        pdf.close()
        
    except ImportError:
        result["issues"].append("未安装 pikepdf，无法验证")
    except Exception as e:
        result["issues"].append(f"验证失败：{e}")
    
    return result


def check_fonts_available() -> dict:
    """
    检查系统字体
    返回：{
        "chinese_fonts": list,
        "missing_fonts": list
    }
    """
    import subprocess
    
    required_fonts = ["SimSun", "SimHei", "Times New Roman"]
    available = []
    missing = []
    
    try:
        if os.name == 'nt':
            # Windows：检查字体注册表
            import winreg
            key = winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts")
            for i in range(winreg.QueryInfoKey(key)[1]):
                font_name = winreg.EnumValue(key, i)[0]
                for req in required_fonts:
                    if req.lower() in font_name.lower():
                        available.append(req)
                        break
            winreg.CloseKey(key)
        else:
            # Linux/macOS：使用 fc-list
            result = subprocess.run(['fc-list', ':family'], capture_output=True, text=True)
            installed = result.stdout.lower()
            for req in required_fonts:
                if req.lower() in installed:
                    available.append(req)
                else:
                    missing.append(req)
        
        for req in required_fonts:
            if req not in available and req not in missing:
                missing.append(req)
        
    except Exception as e:
        missing = required_fonts
        available = []
    
    return {
        "chinese_fonts": available,
        "missing_fonts": missing
    }
