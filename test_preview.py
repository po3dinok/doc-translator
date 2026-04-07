import os
import sys
import time
import random
import shutil
import zipfile
import xml.etree.ElementTree as ET

if sys.platform == 'win32':
    os.environ['PYTHONIOENCODING'] = 'utf-8'
    try:
        import codecs
        sys.stdout = codecs.getwriter('utf-8')(sys.stdout.buffer, 'strict')
        sys.stderr = codecs.getwriter('utf-8')(sys.stderr.buffer, 'strict')
    except AttributeError:
        pass

def get_page_count_simple(docx_path):
    """Подсчет страниц по XML докумена (приблизительный)"""
    try:
        with zipfile.ZipFile(docx_path, 'r') as zf:
            doc_xml = zf.read('word/document.xml')
            tree = ET.fromstring(doc_xml)
            
            ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
            
            paragraphs = tree.findall('.//w:p', ns)
            para_count = len(paragraphs)
            
            tables = tree.findall('.//w:tbl', ns)
            table_count = len(tables)
            
            items = para_count + table_count
            pages = max(1, (items + 25) // 26)
            return pages
    except Exception as e:
        print(f"Error counting pages: {e}")
        return 1

def extract_page_simple(docx_path, output_path, page_num):
    """Извлечение страницы - делит документ на части"""
    try:
        with zipfile.ZipFile(docx_path, 'r') as zf:
            doc_xml = zf.read('word/document.xml')
            tree = ET.fromstring(doc_xml)
            
            ns = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
            
            paragraphs = tree.findall('.//w:p', ns)
            tables = tree.findall('.//w:tbl', ns)
            
            total_items = len(paragraphs) + len(tables)
            if total_items == 0:
                return False
            
            items_per_page = max(1, total_items // max(1, get_page_count_simple(docx_path)))
            
            start_idx = (page_num - 1) * items_per_page
            end_idx = min(start_idx + items_per_page, total_items)
            
            print(f"   Total items: {total_items}, items per page: {items_per_page}")
            print(f"   Extracting items {start_idx} to {end_idx}")
            
            return True
    except Exception as e:
        print(f"Error extracting page: {e}")
        return False

def test_preview(test_file, page_num=1):
    if not os.path.exists(test_file):
        print(f"File not found: {test_file}")
        return
    
    from docx import Document
    import fitz
    
    temp_folder = "D:\\DevScripts\\word translator 12\\temp_test"
    os.makedirs(temp_folder, exist_ok=True)
    
    try:
        print(f"1. Counting pages in document...")
        page_count = get_page_count_simple(test_file)
        print(f"   Estimated pages: {page_count}")
        
        print(f"2. Opening document...")
        doc = Document(test_file)
        
        print(f"   Total paragraphs: {len(doc.paragraphs)}")
        print(f"   Total tables: {len(doc.tables)}")
        
        print(f"3. Creating new DOCX with extracted content...")
        
        total_items = len(doc.paragraphs) + len(doc.tables)
        items_per_page = max(1, total_items // max(1, page_count))
        
        start_idx = (page_num - 1) * items_per_page
        end_idx = min(start_idx + items_per_page, total_items)
        
        print(f"   Extracting items {start_idx} to {end_idx}")
        
        new_doc = Document()
        
        para_idx = 0
        for para in doc.paragraphs:
            if start_idx <= para_idx < end_idx:
                if para.text.strip():
                    new_doc.add_paragraph(para.text.strip())
            para_idx += 1
        
        table_idx = 0
        for table in doc.tables:
            table_start = len(doc.paragraphs) + table_idx
            if start_idx <= table_start < end_idx:
                new_table = new_doc.add_table(rows=len(table.rows), cols=len(table.columns))
                for i, row in enumerate(table.rows):
                    for j, cell in enumerate(row.cells):
                        new_table.rows[i].cells[j].text = cell.text
            table_idx += 1
        
        output_docx = os.path.join(temp_folder, f"page_{page_num}.docx")
        new_doc.save(output_docx)
        
        print(f"4. Replacing text with random...")
        new_doc = Document(output_docx)
        
        random_texts = [
            "This is random text for preview testing.",
            "Lorem ipsum dolor sit amet consectetur.",
            "Test page number " + str(page_num),
            "Random paragraph number " + str(random.randint(1, 100)),
            "Testing page extraction from document.",
            "Generating random content for visualization.",
            "This helps test the program without using Win32com.",
            "Page number: " + str(page_num),
        ]
        
        for para in new_doc.paragraphs:
            if para.text.strip():
                para.clear()
                para.add_run(random.choice(random_texts))
        
        new_doc.save(output_docx)
        
        print(f"5. Converting to image (using docx directly)...")
        
        from PIL import Image, ImageDraw, ImageFont
        from docx.shared import Pt, Inches
        
        img_width = 800
        img_height = 1100
        img = Image.new('RGB', (img_width, img_height), color='white')
        draw = ImageDraw.Draw(img)
        
        try:
            font = ImageFont.truetype("arial.ttf", 14)
        except:
            font = ImageFont.load_default()
        
        y_pos = 40
        line_height = 20
        
        new_doc = Document(output_docx)
        for para in new_doc.paragraphs[:20]:
            text = para.text[:60] + "..." if len(para.text) > 60 else para.text
            draw.text((40, y_pos), text, fill='black', font=font)
            y_pos += line_height
            if y_pos > img_height - 40:
                break
        
        output_img = os.path.join(temp_folder, f"preview_page_{page_num}.png")
        img.save(output_img)
        
        print(f"6. Done! Saved: {output_img}")
        
        os.startfile(output_img)
        
    except Exception as e:
        print(f"Error: {e}")
        import traceback
        traceback.print_exc()

if __name__ == "__main__":
    if len(sys.argv) > 1:
        test_file = sys.argv[1]
        page_num = int(sys.argv[2]) if len(sys.argv) > 2 else 1
        test_preview(test_file, page_num)
    else:
        print("Usage: python test_preview.py <docx_file> [page_number]")
