import os
import re
import sys
import base64
import configparser
from datetime import datetime
from docx import Document


def load_config(config_path='config.ini'):
    """
    加载配置文件
    """
    config = configparser.ConfigParser()
    config.read(config_path, encoding='utf-8')
    
    return {
        'convert_method': config.get('ConvertSettings', 'convert_method', fallback='extract'),
        'image_dir_format': config.get('ConvertSettings', 'image_dir_format', fallback='{filename}_images'),
        'image_name_format': config.get('ConvertSettings', 'image_name_format', fallback='{date}_{index:03d}'),
        'image_format': config.get('ConvertSettings', 'image_format', fallback='png')
    }


def convert_docx_to_md(docx_path, md_path):
    """
    将Word文档转换为Markdown格式，并处理其中的图片
    """
    # 加载配置
    config = load_config()
    
    # 确保目标目录存在
    os.makedirs(os.path.dirname(md_path) if os.path.dirname(md_path) else '.', exist_ok=True)
    
    # 获取文件名（不含扩展名）
    filename = os.path.splitext(os.path.basename(docx_path))[0]
    
    # 只有当转换方式为extract时才创建图片目录
    image_dir = config['image_dir_format'].format(filename=filename)
    if config['convert_method'] == 'extract':
        os.makedirs(image_dir, exist_ok=True)
    
    # 获取今天的日期
    today = datetime.now().strftime('%Y%m%d')
    
    # 图片计数器
    image_index = 1
    
    # 读取Word文档
    doc = Document(docx_path)
    
    # 存储Markdown内容
    md_content = []
    
    # 处理文档内容
    for paragraph in doc.paragraphs:
        # 处理段落文本
        text = paragraph.text.strip()
        if not text:
            continue
        
        # 处理标题（基于段落样式）
        if paragraph.style.name.startswith('Heading'):
            level = int(re.search(r'\d+', paragraph.style.name).group())
            md_content.append(f"{'#' * level} {text}")
        else:
            # 处理普通段落
            md_content.append(text)
    
    # 处理表格
    for table in doc.tables:
        # 添加表格标记
        md_content.append("\n| " + " | ".join([cell.text.strip() for cell in table.rows[0].cells]) + " |")
        md_content.append("| " + " | ".join(["---"] * len(table.rows[0].cells)) + " |")
        
        # 添加表格内容
        for row in table.rows[1:]:
            md_content.append("| " + " | ".join([cell.text.strip() for cell in row.cells]) + " |")
    
    # 处理图片
    for i, rel in enumerate(doc.part.rels.values()):
        if 'image' in rel.target_ref:
            try:
                if config['convert_method'] == 'embed':
                    # 嵌入图片为Base64
                    image_data = base64.b64encode(rel.target_part.blob).decode('utf-8')
                    image_type = rel.target_part.content_type
                    md_content.append(f"\n![图片 {image_index}](data:{image_type};base64,{image_data})")
                    print(f"图片已嵌入到文档中")
                else:
                    # 保存图片到文件
                    # 生成图片文件名
                    image_name = config['image_name_format'].format(
                        date=today,
                        index=image_index
                    ) + '.' + config['image_format']
                    
                    # 图片保存路径
                    image_path = os.path.join(image_dir, image_name)
                    
                    # 保存图片
                    with open(image_path, 'wb') as img_file:
                        img_file.write(rel.target_part.blob)
                    print(f"图片已保存: {image_path}")
                    
                    # 添加图片引用到Markdown
                    md_content.append(f"\n![图片 {image_index}]({image_path})")
                
                # 递增计数器
                image_index += 1
            except Exception as e:
                print(f"处理图片时出错: {e}")
    
    # 将Markdown内容写入文件
    with open(md_path, "w", encoding="utf-8") as md_file:
        md_file.write('\n'.join(md_content))
    
    print(f"文档已成功转换为Markdown格式: {md_path}")


if __name__ == "__main__":
    # 检查命令行参数
    if len(sys.argv) != 2:
        print("使用方法: python convert_docx_to_md.py <docx文件路径>")
        sys.exit(1)
    
    # 获取输入的docx文件路径
    docx_file_path = sys.argv[1]
    
    # 生成同名的md文件路径
    md_file_path = os.path.splitext(docx_file_path)[0] + ".md"
    
    # 执行转换
    convert_docx_to_md(docx_file_path, md_file_path)