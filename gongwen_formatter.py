import os
import sys
from docx import Document
from docx.shared import Pt, Mm, Cm, RGBColor
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING

class GongwenConverter:
    def __init__(self, input_path, output_path=None):
        if not os.path.exists(input_path):
            raise FileNotFoundError(f"找不到文件: {input_path}")
            
        print(f"正在加载文档: {input_path} ...")
        self.doc = Document(input_path)
        
        if output_path is None:
            filename, ext = os.path.splitext(input_path)
            self.output_path = f"{filename}_公文标准版{ext}"
        else:
            self.output_path = output_path

    def run(self):
        """执行转换流程"""
        print("1. 正在应用页面设置 (A4, 边距, 奇偶页)...")
        self.setup_page_layout()
        
        print("2. 正在定义标准样式 (方正小标宋, 仿宋_GB2312)...")
        self.define_standard_styles()
        
        print("3. 正在设置文档网格 (每页22行, 每行28字)...")
        self.setup_doc_grid()
        
        print("4. 正在清洗正文并应用格式...")
        self.process_paragraphs()
        
        print("5. 正在重新生成页码...")
        self.setup_page_numbers()
        
        self.doc.save(self.output_path)
        print(f"✅ 转换完成！已保存为: {self.output_path}")

    def setup_page_layout(self):
        """强制重置页面布局"""
        # 通常公文只有一个Section，但为了保险遍历所有节
        for section in self.doc.sections:
            section.page_height = Mm(297)
            section.page_width = Mm(210)
            section.top_margin = Mm(37)
            section.bottom_margin = Mm(35)
            section.left_margin = Mm(28)
            section.right_margin = Mm(26)
            section.footer_distance = Mm(20)
            section.header_distance = Mm(15)
            
            # 开启奇偶页不同
            section.different_first_page_header_footer = False
            section.even_page_footer.is_linked_to_previous = False
            # 这一步虽不直接暴露属性，但通过访问even_page_footer已隐含开启
            
    def setup_doc_grid(self):
        """强制文档网格 - 核心XML操作"""
        # 只对第一个Section操作即可，通常文档通用
        section = self.doc.sections[0]
        sectPr = section._sectPr
        
        docGrid = sectPr.find(qn('w:docGrid'))
        if docGrid is None:
            docGrid = OxmlElement('w:docGrid')
            sectPr.append(docGrid)
            
        docGrid.set(qn('w:type'), 'linesAndChars')
        
        # 垂直跨度 10.39mm -> 589 twips
        line_pitch_twips = int(10.39 * 2.83465 * 20) 
        docGrid.set(qn('w:linePitch'), str(line_pitch_twips))
        docGrid.set(qn('w:charSpace'), '0')

    def define_standard_styles(self):
        """
        定义标准样式，但不直接应用到Run，
        这主要用于后续段落样式的挂载。
        """
        # 1. 定义正文样式 (Normal)
        style_norm = self.doc.styles['Normal']
        font_norm = style_norm.font
        font_norm.name = '仿宋_GB2312'
        font_norm.size = Pt(16) # 三号
        font_norm.element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋_GB2312')
        font_norm.color.rgb = RGBColor(0, 0, 0) # 纯黑
        
        pf_norm = style_norm.paragraph_format
        pf_norm.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf_norm.line_spacing = Pt(28)
        pf_norm.first_line_indent = Pt(32) # 首行缩进2字符

        # 2. 定义/更新标题样式 (Gongwen Title)
        if 'Gongwen Title' not in self.doc.styles:
            style_title = self.doc.styles.add_style('Gongwen Title', 1)
        else:
            style_title = self.doc.styles['Gongwen Title']
        
        font_title = style_title.font
        font_title.name = '方正小标宋简体'
        font_title.size = Pt(22) # 二号
        font_title.element.rPr.rFonts.set(qn('w:eastAsia'), '方正小标宋简体')
        font_title.bold = False 
        font_title.color.rgb = RGBColor(0, 0, 0)
        
        pf_title = style_title.paragraph_format
        pf_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pf_title.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf_title.line_spacing = Pt(28)
        pf_title.first_line_indent = Pt(0)
        pf_title.space_after = Pt(0)
        pf_title.space_before = Pt(0)

    def process_paragraphs(self):
        """
        核心逻辑：遍历现有段落，清洗格式。
        策略：
        1. 默认第一段为标题。
        2. 其他段落为正文。
        3. 强制清除段落内“Run”级别的字体设置，以确保样式生效。
        """
        paragraphs = self.doc.paragraphs
        
        if not paragraphs:
            return

        for i, p in enumerate(paragraphs):
            # 忽略空段落（可选，为了版面整洁通常不保留过多空行）
            if not p.text.strip():
                continue

            # --- 策略：首段假设为标题 ---
            # 如果你有更复杂的逻辑（比如正则匹配“关于...的通知”），可以在这里修改
            if i == 0: 
                p.style = self.doc.styles['Gongwen Title']
            else:
                p.style = self.doc.styles['Normal']

            # --- 深度清洗 ---
            # 仅仅设置 p.style 是不够的，如果原文档中的文字被手动设置了字体（例如手动设为了宋体），
            # 样式就不会生效。必须遍历 p.runs 清除直接格式。
            for run in p.runs:
                run.font.name = None # 清除手动字体
                run.font.size = None # 清除手动字号
                run.font.bold = None
                run.font.italic = None
                # 重新强制指定中文字体，防止Word回退到默认
                if i == 0:
                    run.font.name = '方正小标宋简体'
                    run.element.rPr.rFonts.set(qn('w:eastAsia'), '方正小标宋简体')
                else:
                    run.font.name = '仿宋_GB2312'
                    run.element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋_GB2312')

        # 简单处理表格内文字（如果有表格）
        for table in self.doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        p.style = self.doc.styles['Normal']
                        # 表格内通常不缩进，或者缩进较小，这里暂且保持Normal的缩进
                        # 也可以手动清除缩进: p.paragraph_format.first_line_indent = 0
                        for run in p.runs:
                            run.font.name = '仿宋_GB2312'
                            run.element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋_GB2312')
                            run.font.size = Pt(16)

    def _create_page_number_field(self, run):
        """创建页码域代码"""
        fldChar1 = OxmlElement('w:fldChar')
        fldChar1.set(qn('w:fldCharType'), 'begin')
        instrText = OxmlElement('w:instrText')
        instrText.set(qn('xml:space'), 'preserve')
        instrText.text = "PAGE"
        fldChar2 = OxmlElement('w:fldChar')
        fldChar2.set(qn('w:fldCharType'), 'end')
        run._r.append(fldChar1)
        run._r.append(instrText)
        run._r.append(fldChar2)

    def setup_page_numbers(self):
        """重新生成符合标准的页码"""
        section = self.doc.sections[0]
        
        def set_font(run):
            run.font.name = '宋体'
            run.font.size = Pt(14)
            run.font.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

        # 1. 奇数页
        footer_odd = section.footer
        # 清除旧页脚
        footer_odd.is_linked_to_previous = False
        for p in list(footer_odd.paragraphs): 
            p._element.getparent().remove(p._element)
            
        p = footer_odd.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.right_indent = Pt(14) # 空一字
        p.paragraph_format.space_after = Pt(0)
        
        r1 = p.add_run("- ")
        set_font(r1)
        r2 = p.add_run()
        set_font(r2)
        self._create_page_number_field(r2)
        r3 = p.add_run(" -")
        set_font(r3)

        # 2. 偶数页
        footer_even = section.even_page_footer
        footer_even.is_linked_to_previous = False
        for p in list(footer_even.paragraphs):
            p._element.getparent().remove(p._element)
            
        p_even = footer_even.add_paragraph()
        p_even.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_even.paragraph_format.left_indent = Pt(14) # 空一字
        p_even.paragraph_format.space_after = Pt(0)
        
        r_e1 = p_even.add_run("- ")
        set_font(r_e1)
        r_e2 = p_even.add_run()
        set_font(r_e2)
        self._create_page_number_field(r_e2)
        r_e3 = p_even.add_run(" -")
        set_font(r_e3)

if __name__ == "__main__":
    # 获取脚本所在目录的绝对路径，解决VS Code找不到文件的问题
    script_dir = os.path.dirname(os.path.abspath(__file__))
    
    # --- 用户在这里修改输入文件路径 ---
    # 使用 os.path.join 拼接路径，确保只在脚本同级目录下查找
    input_file = os.path.join(script_dir, "test.docx")  
    # -------------------------------

    if not os.path.exists(input_file):
        print(f"错误：在以下路径找不到文件：\n{input_file}")
        print("请确保 Word 文档和 Python 脚本在同一个文件夹内。")
    else:
        try:
            converter = GongwenConverter(input_file)
            converter.run()
        except Exception as e:
            print(f"程序运行出错: {e}")