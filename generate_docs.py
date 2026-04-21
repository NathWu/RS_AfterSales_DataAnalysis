"""
VB程序封装教程 - PPTX和PDF生成脚本
"""
from pptx import Presentation
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import landscape, letter
from reportlab.lib.units import inch
from PIL import Image
import os

# 幻灯片文件列表（按顺序）
slide_files = [
    'PPT_Slide_01_Cover.png',
    'PPT_Slide_02_VB_Project_Structure.png',
    'PPT_Slide_03_Absolute_Path_Repair.png',
    'PPT_Slide_04_MyType_Configuration.png',
    'PPT_Slide_05_MSBuild_Compilation.png',
    'PPT_Slide_06_Dependencies_DLL.png',
    'PPT_Slide_07_Installation_Scripts.png',
    'PPT_Slide_08_Testing_Verification.png',
    'PPT_Slide_09_Summary_Recommendations.png'
]

workspace = r'C:\Users\nwu\RS_API\RS_API_vb_V07_URD_Creation'

def create_pptx():
    """创建PPTX演示文稿"""
    print("Creating PPTX...")
    prs = Presentation()
    # 16:9 aspect ratio in EMUs (1 inch = 914400 EMUs)
    # 使用整数计算: 13.333 = 40/3, 7.5 = 15/2
    prs.slide_width = 914400 * 40 // 3  # 12192000 EMUs
    prs.slide_height = 914400 * 15 // 2  # 6858000 EMUs
    
    for slide_file in slide_files:
        slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank layout
        img_path = os.path.join(workspace, slide_file)
        if os.path.exists(img_path):
            slide.shapes.add_picture(img_path, 0, 0, width=int(prs.slide_width), height=int(prs.slide_height))
            print(f"  Added {slide_file}")
    
    pptx_path = os.path.join(workspace, 'VB_Program_Packaging_Tutorial.pptx')
    prs.save(pptx_path)
    print(f"PPTX saved to: {pptx_path}")
    return pptx_path

def create_pdf():
    """创建PDF文档"""
    print("\nCreating PDF...")
    
    # 幻灯片图片尺寸
    img_width = 1920
    img_height = 1080
    
    # 计算PDF页面尺寸（保持16:9比例，基于letter纸张）
    pdf_width, pdf_height = landscape(letter)
    
    pdf_path = os.path.join(workspace, 'VB_Program_Packaging_Tutorial.pdf')
    c = canvas.Canvas(pdf_path, pagesize=landscape(letter))
    
    for slide_file in slide_files:
        img_path = os.path.join(workspace, slide_file)
        if os.path.exists(img_path):
            # 计算缩放比例以适应PDF页面
            scale = min(pdf_width / img_width, pdf_height / img_height) * 0.95
            x_offset = (pdf_width - img_width * scale) / 2
            y_offset = (pdf_height - img_height * scale) / 2
            
            c.drawImage(img_path, x_offset, y_offset, width=img_width * scale, height=img_height * scale)
            print(f"  Added {slide_file}")
            c.showPage()  # 新建页面
    
    c.save()
    print(f"PDF saved to: {pdf_path}")
    return pdf_path

if __name__ == '__main__':
    print("=" * 60)
    print("VB Program Packaging Tutorial - Document Generator")
    print("=" * 60)
    
    # 创建PPTX
    pptx_file = create_pptx()
    
    # 创建PDF
    pdf_file = create_pdf()
    
    print("\n" + "=" * 60)
    print("Generation Complete!")
    print("=" * 60)
    print(f"PPTX: {pptx_file}")
    print(f"PDF:  {pdf_file}")
