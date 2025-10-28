from flask import Flask, render_template, request, jsonify, send_file
import os
from openai import OpenAI
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pptx import Presentation
from pptx.util import Inches as PptInches, Pt as PptPt
from pptx.enum.text import PP_ALIGN
from datetime import datetime
import io

app = Flask(__name__)
app.config['SECRET_KEY'] = 'tan-thanh-school-2025'

client = OpenAI(api_key=os.environ.get('OPENAI_API_KEY'))

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/generate', methods=['POST'])
def generate_content():
    try:
        data = request.json
        
        subject = data.get('subject', '')
        grade = data.get('grade', '')
        lesson_title = data.get('lesson_title', '')
        duration = data.get('duration', '1')
        objectives = data.get('objectives', '')
        main_content = data.get('main_content', '')
        teaching_methods = data.get('teaching_methods', '')
        materials = data.get('materials', '')
        
        prompt = f"""Bạn là một giáo viên giàu kinh nghiệm tại trường THCS Tân Thanh. Hãy tạo nội dung chi tiết cho bài giảng với thông tin sau:

Môn học: {subject}
Khối lớp: {grade}
Tên bài: {lesson_title}
Thời lượng: {duration} tiết
Mục tiêu: {objectives}
Nội dung chính: {main_content}
Phương pháp: {teaching_methods}
Thiết bị: {materials}

Hãy tạo nội dung bài giảng theo cấu trúc sau:

1. MỤC TIÊU BÀI HỌC
- Về kiến thức
- Về kỹ năng
- Về thái độ

2. CHUẨN BỊ
- Giáo viên
- Học sinh

3. CÁC HOẠT ĐỘNG DẠY HỌC

Hoạt động 1: Khởi động (5-7 phút)
- Mục tiêu
- Nội dung cụ thể
- Cách thức tổ chức

Hoạt động 2: Hình thành kiến thức mới (20-25 phút)
- Mục tiêu
- Nội dung cụ thể
- Cách thức tổ chức

Hoạt động 3: Luyện tập - Thực hành (10-15 phút)
- Mục tiêu
- Nội dung cụ thể
- Cách thức tổ chức

Hoạt động 4: Vận dụng và mở rộng (3-5 phút)
- Mục tiêu
- Nội dung cụ thể
- Cách thức tổ chức

4. ĐÁNH GIÁ
- Phương pháp đánh giá
- Tiêu chí đánh giá

5. DẶN DÒ
- Bài tập về nhà
- Chuẩn bị cho tiết sau

Hãy viết chi tiết, cụ thể và phù hợp với đối tượng học sinh THCS."""

        response = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {"role": "system", "content": "Bạn là một giáo viên THCS chuyên nghiệp, có kinh nghiệm trong việc soạn giáo án theo phương pháp dạy học tích cực."},
                {"role": "user", "content": prompt}
            ],
            temperature=0.7,
            max_tokens=2500
        )
        
        generated_content = response.choices[0].message.content
        
        result = {
            'lesson_info': {
                'subject': subject,
                'grade': grade,
                'lesson_title': lesson_title,
                'duration': duration,
                'objectives': objectives,
                'main_content': main_content,
                'teaching_methods': teaching_methods,
                'materials': materials
            },
            'content': generated_content
        }
        
        return jsonify(result)
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/export/word', methods=['POST'])
def export_word():
    try:
        data = request.json
        lesson_info = data.get('lesson_info', {})
        content = data.get('content', '')
        
        doc = Document()
        
        section = doc.sections[0]
        section.page_height = Inches(11.69)
        section.page_width = Inches(8.27)
        section.top_margin = Inches(0.79)
        section.bottom_margin = Inches(0.79)
        section.left_margin = Inches(0.79)
        section.right_margin = Inches(0.79)
        
        title = doc.add_heading('TRƯỜNG THCS TÂN THANH', level=1)
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        title_run = title.runs[0]
        title_run.font.size = Pt(16)
        title_run.font.bold = True
        title_run.font.color.rgb = RGBColor(0, 51, 102)
        
        subtitle = doc.add_heading('GIÁO ÁN', level=2)
        subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
        subtitle_run = subtitle.runs[0]
        subtitle_run.font.size = Pt(14)
        subtitle_run.font.color.rgb = RGBColor(0, 51, 102)
        
        doc.add_paragraph()
        
        info_table = doc.add_table(rows=6, cols=2)
        info_table.style = 'Light Grid Accent 1'
        
        info_data = [
            ('Môn học:', lesson_info.get('subject', '')),
            ('Khối:', lesson_info.get('grade', '')),
            ('Tên bài:', lesson_info.get('lesson_title', '')),
            ('Thời lượng:', f"{lesson_info.get('duration', '1')} tiết"),
            ('Ngày soạn:', datetime.now().strftime('%d/%m/%Y')),
            ('Giáo viên:', '________________________')
        ]
        
        for i, (label, value) in enumerate(info_data):
            row = info_table.rows[i]
            row.cells[0].text = label
            row.cells[1].text = value
            row.cells[0].paragraphs[0].runs[0].font.bold = True
        
        doc.add_paragraph()
        
        lines = content.split('\n')
        i = 0
        while i < len(lines):
            line = lines[i].strip()
            
            if not line:
                i += 1
                continue
            
            if line.startswith(('1.', '2.', '3.', '4.', '5.', 'Hoạt động')):
                heading = doc.add_heading(line, level=2)
                heading_run = heading.runs[0]
                heading_run.font.size = Pt(13)
                heading_run.font.color.rgb = RGBColor(0, 102, 204)
            elif line.startswith('-') or line.startswith('•'):
                doc.add_paragraph(line.lstrip('- •').strip(), style='List Bullet')
            else:
                para = doc.add_paragraph(line)
                para_run = para.runs[0]
                para_run.font.size = Pt(12)
            
            i += 1
        
        footer = doc.sections[0].footer
        footer_para = footer.paragraphs[0]
        footer_para.text = f"Trang | Giáo án {lesson_info.get('subject', '')} - Khối {lesson_info.get('grade', '')}"
        footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        file_stream = io.BytesIO()
        doc.save(file_stream)
        file_stream.seek(0)
        
        return send_file(
            file_stream,
            mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            as_attachment=True,
            download_name=f"Giao_An_{lesson_info.get('subject', 'Bai_Hoc')}_{lesson_info.get('lesson_title', 'Bai_Hoc').replace(' ', '_')}.docx"
        )
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/export/powerpoint', methods=['POST'])
def export_powerpoint():
    try:
        data = request.json
        lesson_info = data.get('lesson_info', {})
        content = data.get('content', '')
        
        prs = Presentation()
        prs.slide_width = PptInches(10)
        prs.slide_height = PptInches(7.5)
        
        title_slide_layout = prs.slide_layouts[0]
        slide = prs.slides.add_slide(title_slide_layout)
        
        title = slide.shapes.title
        title.text = f"{lesson_info.get('subject', '')}: {lesson_info.get('lesson_title', '')}"
        
        try:
            if len(slide.placeholders) > 1:
                subtitle = slide.placeholders[1]
                subtitle.text = f"Khối {lesson_info.get('grade', '')} - {lesson_info.get('duration', '1')} tiết\nTrường THCS Tân Thanh"
        except:
            pass
        
        try:
            title.text_frame.paragraphs[0].font.size = PptPt(40)
            title.text_frame.paragraphs[0].font.bold = True
            title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
        except:
            pass
        
        lines = content.split('\n')
        current_section_title = ""
        current_section_content = []
        
        for line in lines:
            line = line.strip()
            if not line:
                continue
                
            if line.startswith(('1.', '2.', '3.', '4.', '5.', 'Hoạt động')):
                if current_section_title and current_section_content:
                    add_content_slide(prs, current_section_title, current_section_content)
                    
                current_section_title = line
                current_section_content = []
            else:
                if current_section_title:
                    current_section_content.append(line)
        
        if current_section_title and current_section_content:
            add_content_slide(prs, current_section_title, current_section_content)
        
        blank_slide_layout = prs.slide_layouts[6]
        slide = prs.slides.add_slide(blank_slide_layout)
        
        left = PptInches(1)
        top = PptInches(3)
        width = PptInches(8)
        height = PptInches(1.5)
        
        txBox = slide.shapes.add_textbox(left, top, width, height)
        tf = txBox.text_frame
        tf.text = "Cảm ơn các em đã chú ý lắng nghe!"
        
        try:
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            p.font.size = PptPt(36)
            p.font.bold = True
            p.font.color.rgb = RGBColor(0, 51, 102)
        except:
            pass
        
        file_stream = io.BytesIO()
        prs.save(file_stream)
        file_stream.seek(0)
        
        return send_file(
            file_stream,
            mimetype='application/vnd.openxmlformats-officedocument.presentationml.presentation',
            as_attachment=True,
            download_name=f"Bai_Giang_{lesson_info.get('subject', 'Bai_Hoc')}_{lesson_info.get('lesson_title', 'Bai_Hoc').replace(' ', '_')}.pptx"
        )
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500

def add_content_slide(prs, title_text, content_list):
    try:
        bullet_slide_layout = prs.slide_layouts[1]
        slide = prs.slides.add_slide(bullet_slide_layout)
        
        title = slide.shapes.title
        title.text = title_text
        
        try:
            title.text_frame.paragraphs[0].font.size = PptPt(32)
            title.text_frame.paragraphs[0].font.bold = True
            title.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 102, 204)
        except:
            pass
        
        if len(slide.placeholders) > 1:
            body_shape = slide.placeholders[1]
            tf = body_shape.text_frame
            tf.clear()
            
            for i, content in enumerate(content_list[:8]):
                if not content.strip():
                    continue
                    
                if i == 0:
                    p = tf.paragraphs[0]
                else:
                    p = tf.add_paragraph()
                
                p.text = content.lstrip('- •').strip()
                p.level = 0
                
                try:
                    p.font.size = PptPt(18)
                    p.space_after = PptPt(12)
                except:
                    pass
    except Exception as e:
        pass

if __name__ == '__main__':
    os.makedirs('generated_files', exist_ok=True)
    app.run(host='0.0.0.0', port=5000, debug=True)
