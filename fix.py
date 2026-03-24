from docx import Document
from docx.shared import Pt
import re
import os

def convert_citations_to_superscript(input_path, output_path=None):
    """
    读取Word文档，将[X]格式的引用标识转换为上标格式
    改进版：处理分散在多个run中的引用标识
    """
    
    if output_path is None:
        file_name, file_ext = os.path.splitext(input_path)
        output_path = f"{file_name}_上标版{file_ext}"
    
    doc = Document(input_path)
    citation_pattern = r'\[([^\]]+)\]'
    total_replacements = 0
    
    def process_paragraph(paragraph):
        nonlocal total_replacements
        
        # 方法1：尝试直接替换文本（如果引用在一个run内）
        full_text = paragraph.text
        if '[' in full_text and ']' in full_text:
            # 检查是否匹配
            matches = list(re.finditer(citation_pattern, full_text))
            if matches:
                # 保存原始样式信息
                runs_info = []
                for run in paragraph.runs:
                    runs_info.append({
                        'text': run.text,
                        'bold': run.bold,
                        'italic': run.italic,
                        'font_name': run.font.name,
                        'font_size': run.font.size
                    })
                
                # 清空段落
                paragraph.clear()
                
                last_end = 0
                for match in matches:
                    start, end = match.span()
                    citation_content = match.group(1)
                    
                    # 添加匹配前的文本
                    if start > last_end:
                        before_text = full_text[last_end:start]
                        if before_text:
                            run = paragraph.add_run(before_text)
                    
                    # 添加上标引用
                    sup_run = paragraph.add_run(f'[{citation_content}]')
                    sup_run.font.superscript = True
                    total_replacements += 1
                    
                    last_end = end
                
                # 添加剩余文本
                if last_end < len(full_text):
                    after_text = full_text[last_end:]
                    if after_text:
                        run = paragraph.add_run(after_text)
                
                return True
        return False
    
    # 处理所有段落
    for para in doc.paragraphs:
        process_paragraph(para)
    
    # 处理所有表格
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    process_paragraph(para)
    
    # 处理页眉页脚
    for section in doc.sections:
        for header in [section.header, section.first_page_header, section.even_page_header]:
            if header:
                for para in header.paragraphs:
                    process_paragraph(para)
        for footer in [section.footer, section.first_page_footer, section.even_page_footer]:
            if footer:
                for para in footer.paragraphs:
                    process_paragraph(para)
    
    doc.save(output_path)
    print(f"✅ 文档处理完成！")
    print(f"📄 原文件: {input_path}")
    print(f"📄 新文件: {output_path}")
    print(f"📝 共处理了 {total_replacements} 个引用标识")
    
    return output_path

# 调试版本：先检查文档内容
def debug_document(input_path):
    """调试函数：查看文档实际内容结构"""
    doc = Document(input_path)
    
    print("=== 文档调试信息 ===")
    print(f"段落总数: {len(doc.paragraphs)}")
    
    for i, para in enumerate(doc.paragraphs[:5]):  # 只看前5段
        print(f"\n--- 段落 {i} ---")
        print(f"完整文本: {repr(para.text)}")
        print(f"Run数量: {len(para.runs)}")
        for j, run in enumerate(para.runs):
            print(f"  Run {j}: {repr(run.text)}")

if __name__ == "__main__":
    input_file = r"六修.docx"
    
    # 先调试查看内容
    print("正在检查文档结构...")
    debug_document(input_file)
    
    print("\n" + "="*50)
    print("开始处理文档...")
    
    try:
        new_file = convert_citations_to_superscript(input_file)
        print(f"\n🎉 成功！新文档已保存至: {new_file}")
    except Exception as e:
        print(f"❌ 处理出错: {e}")
        import traceback
        traceback.print_exc()