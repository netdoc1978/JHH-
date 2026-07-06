#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
文档脱敏工具 - Android 手机版
支持 Word、Excel、PDF、TXT 文档的批量脱敏处理
"""

import os
import re
import threading
from datetime import datetime

# Kivy 导入
from kivy.app import App
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.button import Button
from kivy.uix.filechooser import FileChooserIconView
from kivy.uix.label import Label
from kivy.uix.popup import Popup
from kivy.uix.progressbar import ProgressBar
from kivy.uix.scrollview import ScrollView
from kivy.uix.textinput import TextInput
from kivy.uix.togglebutton import ToggleButton
from kivy.core.text import LabelBase
from kivy.properties import ListProperty, StringProperty
from kivy.lang import Builder

# 文档处理库
try:
    from docx import Document
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

try:
    from pypdf import PdfReader, PdfWriter
    HAS_PYPDF = True
except ImportError:
    try:
        from PyPDF2 import PdfReader, PdfWriter
        HAS_PYPDF = True
    except ImportError:
        HAS_PYPDF = False


# 脱敏引擎
class DesensitizationEngine:
    """脱敏引擎"""

    def __init__(self):
        # 脱敏规则列表
        self.rules = [
            # === 通用规则 ===
            # 手机号脱敏
            (r'(1[3-9]\d)(\d{4})(\d{4})', r'\1****\3'),
            # 身份证号脱敏
            (r'(\d{3})(\d{11})(\d{4})', r'\1***********\3'),
            # 银行卡号脱敏
            (r'(\d{4})(\d{9,12})(\d{4})', r'\1****\3'),
            # 邮箱脱敏
            (r'([\w.-]+)(@[\w.-]+\.\w+)', lambda m: m.group(1)[0] + '***' + m.group(2)),
            # IP地址脱敏
            (r'(\d{1,3}\.\d{1,3}\.)(\d{1,3}\.\d{1,3})', r'\1***.***'),
            # 固话号码脱敏
            (r'(\d{3,4}-)?(\d{7,8})', r'***-*******'),
            # === 医疗相关规则 ===
            # 病例号：BLH + 数字
            (r'([Bb][Ll][Hh])[\-_]?(\d+)', lambda m: m.group(1) + '-***'),
            # 病案号：BAH / BAR + 数字
            (r'([Bb][Aa][Hh])[\-_]?(\d+)', lambda m: m.group(1) + '-***'),
            (r'([Bb][Aa][Rr])[\-_]?(\d+)', lambda m: m.group(1) + '-***'),
            # 门诊号：MZH + 数字
            (r'([Mm][Zz][Hh])[\-_]?(\d+)', lambda m: m.group(1) + '-***'),
            # 住院号：ZYH + 数字
            (r'([Zz][Yy][Hh])[\-_]?(\d+)', lambda m: m.group(1) + '-***'),
            # 发票号：FPH + 数字
            (r'([Ff][Pp][Hh])[\-_]?(\d+)', lambda m: m.group(1) + '-***'),
            # 医保卡号：YB + 数字
            (r'([Yy][Bb])[\-_]?(\d{6,})', lambda m: m.group(1) + '-******'),
        ]

        # 常见姓氏列表（用于姓名脱敏）
        self.common_surnames = [
            '王', '李', '张', '刘', '陈', '杨', '赵', '黄', '周', '吴',
            '徐', '孙', '胡', '朱', '高', '林', '何', '郭', '马', '罗',
            '梁', '宋', '郑', '谢', '韩', '唐', '冯', '于', '董', '萧',
            '程', '曹', '袁', '邓', '许', '傅', '沈', '曾', '彭', '吕',
            '苏', '卢', '蒋', '蔡', '贾', '丁', '魏', '薛', '叶', '阎',
            '余', '潘', '杜', '戴', '夏', '钟', '汪', '田', '任', '姜',
            '范', '方', '石', '姚', '谭', '廖', '邹', '熊', '金', '陆',
            '郝', '孔', '白', '崔', '康', '毛', '邱', '秦', '江', '史',
        ]

    def redact_text(self, text):
        """对文本进行脱敏处理"""
        if not text:
            return text
        result = text
        for pattern, replacement in self.rules:
            if callable(replacement):
                result = re.sub(pattern, replacement, result)
            else:
                result = re.sub(pattern, replacement, result)

        # 姓名脱敏（基于上下文的二次处理）
        result = self._redact_names(result)

        return result

    def _redact_names(self, text):
        """对姓名进行脱敏处理"""
        if not text:
            return text

        # 模式1：姓名：XXX 或 患者姓名：XXX 等
        name_patterns = [
            r'(姓名[：:]\s*)([^\s一-龥]{1,4})',
            r'(患者姓名[：:]\s*)([^\s一-龥]{1,4})',
            r'(就诊人[：:]\s*)([^\s一-龥]{1,4})',
            r'(病人姓名[：:]\s*)([^\s一-龥]{1,4})',
        ]

        for pattern in name_patterns:
            text = re.sub(pattern, lambda m: m.group(1) + m.group(2)[0] + '*', text)

        # 模式2：常见姓氏 + 1-2个汉字
        surname_pattern = '|'.join(self.common_surnames)
        text = re.sub(
            rf'({surname_pattern})[一-龥]{{1,2}}',
            lambda m: m.group(1) + '*',
            text
        )

        return text

    def redact_file(self, input_path, output_dir):
        """对单个文件进行脱敏处理"""
        ext = os.path.splitext(input_path)[1].lower()
        filename = os.path.basename(input_path)

        try:
            if ext == '.txt':
                return self._redact_txt(input_path, output_dir, filename)
            elif ext == '.docx':
                if not HAS_DOCX:
                    raise Exception("缺少 python-docx 库")
                return self._redact_docx(input_path, output_dir, filename)
            elif ext in ['.xlsx', '.xls']:
                if not HAS_OPENPYXL:
                    raise Exception("缺少 openpyxl 库")
                return self._redact_xlsx(input_path, output_dir, filename)
            elif ext == '.pdf':
                if not HAS_PYPDF:
                    raise Exception("缺少 pypdf 库")
                return self._redact_pdf(input_path, output_dir, filename)
            else:
                raise Exception(f"不支持的文件格式: {ext}")
        except Exception as e:
            return False, str(e)

    def _redact_txt(self, input_path, output_dir, filename):
        """处理 TXT 文件"""
        with open(input_path, 'r', encoding='utf-8', errors='ignore') as f:
            content = f.read()
        redacted = self.redact_text(content)

        output_path = os.path.join(output_dir, filename)
        with open(output_path, 'w', encoding='utf-8') as f:
            f.write(redacted)
        return True, output_path

    def _redact_docx(self, input_path, output_dir, filename):
        """处理 Word 文档"""
        doc = Document(input_path)
        for para in doc.paragraphs:
            if para.text:
                para.text = self.redact_text(para.text)
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    if cell.text:
                        cell.text = self.redact_text(cell.text)

        output_path = os.path.join(output_dir, filename)
        doc.save(output_path)
        return True, output_path

    def _redact_xlsx(self, input_path, output_dir, filename):
        """处理 Excel 文件"""
        wb = openpyxl.load_workbook(input_path)
        for sheet_name in wb.sheetnames:
            sheet = wb[sheet_name]
            for row in sheet.iter_rows():
                for cell in row:
                    if cell.value and isinstance(cell.value, str):
                        cell.value = self.redact_text(cell.value)

        output_path = os.path.join(output_dir, filename)
        wb.save(output_path)
        return True, output_path

    def _redact_pdf(self, input_path, output_dir, filename):
        """处理 PDF 文件"""
        reader = PdfReader(input_path)
        writer = PdfWriter()

        for page in reader.pages:
            text = page.extract_text()
            if text:
                redacted_text = self.redact_text(text)
                page.set_text(redacted_text)
            writer.add_page(page)

        output_path = os.path.join(output_dir, filename)
        with open(output_path, 'wb') as f:
            writer.write(f)
        return True, output_path


# Kivy 界面
Builder.load_string('''
<DesensitizeApp>:
    orientation: 'vertical'
    padding: 10
    spacing: 10

    # 标题
    BoxLayout:
        size_hint_y: 0.12
        canvas.before:
            Color:
                rgba: 0.17, 0.24, 0.31, 1
            Rectangle:
                pos: self.pos
                size: self.size
        Label:
            text: '📄 文档脱敏工具'
            font_size: '22sp'
            bold: True
            color: 1, 1, 1, 1

    # 文件选择区
    BoxLayout:
        size_hint_y: 0.35
        orientation: 'vertical'

        Label:
            text: '已选择的文件:'
            size_hint_y: 0.15
            halign: 'left'
            text_size: self.size
            padding_x: 5

        FileChooserIconView:
            id: file_chooser
            filters: ['*.txt', '*.docx', '*.xlsx', '*.xls', '*.pdf']
            multiselect: True
            path: '/storage/emulated/0/Download'

        BoxLayout:
            size_hint_y: 0.2
            spacing: 5

            Button:
                text: '添加文件'
                on_press: root.add_files()
                background_color: 0.2, 0.6, 0.86, 1

            Button:
                text: '添加文件夹'
                on_press: root.add_folder()
                background_color: 0.2, 0.6, 0.86, 1

            Button:
                text: '清空'
                on_press: root.clear_files()
                background_color: 0.9, 0.3, 0.3, 1

    # 输出目录
    BoxLayout:
        size_hint_y: 0.12
        Label:
            text: '输出目录:'
            size_hint_x: 0.25
        TextInput:
            id: output_dir
            text: '/storage/emulated/0/文档脱敏工具/output'
            size_hint_x: 0.75
            multiline: False

    # 脱敏规则说明
    BoxLayout:
        size_hint_y: 0.15
        canvas.before:
            Color:
                rgba: 0.93, 0.94, 0.95, 1
            Rectangle:
                pos: self.pos
                size: self.size
        Label:
            text: '脱敏规则: 手机号/身份证/银行卡/邮箱/IP/固话'
            font_size: '11sp'
            color: 0.3, 0.3, 0.3, 1

    # 进度条
    BoxLayout:
        size_hint_y: 0.08
        ProgressBar:
            id: progress_bar
            max: 100
            value: 0

    # 日志区
    BoxLayout:
        size_hint_y: 0.18
        orientation: 'vertical'
        Label:
            text: '处理日志:'
            size_hint_y: 0.2
            halign: 'left'
            text_size: self.size
            padding_x: 5
        ScrollView:
            size_hint_y: 0.8
            TextInput:
                id: log_text
                readonly: True
                font_size: '10sp'

    # 开始按钮
    Button:
        size_hint_y: 0.15
        text: '🚀 开始脱敏处理'
        font_size: '18sp'
        bold: True
        background_color: 0.15, 0.68, 0.38, 1
        on_press: root.start_process()
''')


class DesensitizeApp(App):
    """主应用"""

    def build(self):
        self.engine = DesensitizationEngine()
        self.selected_files = []
        self.processing = False
        return DesensitizeRoot()

    def on_start(self):
        # 检查依赖
        missing = []
        if not HAS_DOCX:
            missing.append("python-docx")
        if not HAS_OPENPYXL:
            missing.append("openpyxl")
        if not HAS_PYPDF:
            missing.append("pypdf")

        if missing:
            self.root.show_popup("依赖警告",
                f"缺少以下库: {', '.join(missing)}\n部分功能可能不可用。")


class DesensitizeRoot(BoxLayout):
    """根布局类，对应 KV 中的 root"""

    def add_files(self):
        """添加文件"""
        chooser = self.ids.file_chooser
        files = chooser.selection
        if files:
            for f in files:
                if f not in self.parent.parent.selected_files:
                    self.parent.parent.selected_files.append(f)
            self.update_chooser()

    def add_folder(self):
        """添加文件夹"""
        pass  # Android 文件选择器不支持文件夹选择

    def clear_files(self):
        """清空文件列表"""
        self.parent.parent.selected_files.clear()
        self.ids.file_chooser.selection.clear()

    def update_chooser(self):
        """更新文件选择器显示"""
        chooser = self.ids.file_chooser
        # 刷新文件列表
        chooser._update_files()

    def start_process(self):
        """开始处理"""
        app = self.parent.parent

        if app.processing:
            return

        if not app.selected_files:
            self.show_popup("提示", "请先添加要脱敏的文件")
            return

        output_dir = self.ids.output_dir.text
        if not os.path.exists(output_dir):
            try:
                os.makedirs(output_dir)
            except Exception as e:
                self.show_popup("错误", f"无法创建输出目录: {e}")
                return

        # 禁用按钮，标记处理中
        app.processing = True
        self.ids.log_text.text = ""

        # 在后台线程处理
        thread = threading.Thread(target=self._process_files, args=(output_dir, app))
        thread.daemon = True
        thread.start()

    def _process_files(self, output_dir, app):
        """处理文件（后台线程）"""
        total = len(app.selected_files)
        success = 0
        failed = 0

        for i, filepath in enumerate(app.selected_files):
            self._log(f"正在处理: {os.path.basename(filepath)}")

            ok, result = app.engine.redact_file(filepath, output_dir)

            if ok:
                success += 1
                self._log(f"✓ 完成: {os.path.basename(filepath)}")
            else:
                failed += 1
                self._log(f"✗ 失败: {os.path.basename(filepath)} - {result}")

            # 更新进度
            progress = (i + 1) / total * 100
            self._update_progress(progress)

        self._process_complete(success, failed, output_dir, app)

    def _log(self, message):
        """添加日志"""
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.ids.log_text.text += f"[{timestamp}] {message}\n"

    def _update_progress(self, value):
        """更新进度条"""
        self.ids.progress_bar.value = value

    def _process_complete(self, success, failed, output_dir, app):
        """处理完成"""
        app.processing = False
        self.ids.progress_bar.value = 0
        self._log(f"=== 处理完成 === 成功: {success}, 失败: {failed}")
        self.show_popup("完成",
            f"处理完成！\n\n成功: {success} 个\n失败: {failed} 个\n\n输出目录: {output_dir}")

    def show_popup(self, title, message):
        """显示弹窗"""
        popup = Popup(title=title,
                     content=Label(text=message),
                     size_hint=(0.8, 0.4))
        popup.open()


if __name__ == '__main__':
    DesensitizeApp().run()
