#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
JHH 文档脱敏工具 V1.0
支持 Word、Excel、PDF、TXT 文档的批量脱敏处理
"""

import os
import re
import sys
import shutil
import io
from datetime import datetime
from tkinter import *
from tkinter import filedialog, messagebox, scrolledtext
from tkinter.ttk import Progressbar
import threading

# 单实例检查
import socket
try:
    sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    sock.bind(('127.0.0.1', 19999))
    sock.listen(1)
    SINGLE_INSTANCE = True
except OSError:
    # 端口已被占用，说明已有实例在运行
    messagebox.showwarning("警告", "JHH 文档脱敏工具已在运行中！")
    sys.exit(0)

# 文档处理库（可选导入，缺库时给出提示）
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


class DesensitizationRule:
    """单个脱敏规则"""

    def __init__(self, name, pattern, description, enabled=True, replacement_func=None):
        self.name = name
        self.pattern = pattern
        self.description = description
        self.enabled = enabled
        self.replacement_func = replacement_func  # 自定义脱敏函数

    def redact(self, text):
        """对文本应用此规则进行脱敏"""
        if not self.enabled:
            return text

        if self.replacement_func:
            return re.sub(self.pattern, self.replacement_func, text)
        else:
            return re.sub(self.pattern, lambda m: 'X' * len(m.group(0)), text)


class DesensitizationEngine:
    """脱敏引擎，管理所有脱敏规则"""

    def __init__(self):
        self.rules = []
        self._init_rules()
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
        # 排除列表：看起来像姓氏但实际是常用字/部首的
        self.excluded_chars = set([
            '身', '耳', '牙', '舌', '心', '手', '足', '日', '月', '木',
            '水', '火', '土', '金', '石', '田', '山', '川', '风', '雨',
            '天', '地', '人', '大', '小', '中', '上', '下', '左', '右',
            '白', '黑', '青', '红', '黄', '蓝', '绿', '长', '短', '高',
            '低', '男', '女', '老', '少', '子', '父', '母', '兄', '弟',
            '姐', '妹', '夫', '妻', '室', '屋', '门', '窗', '床', '桌',
            '椅', '柜', '书', '笔', '纸', '车', '船', '马', '牛', '羊',
            '猪', '狗', '猫', '鸡', '鸭', '鱼', '肉', '米', '面', '盐',
            '油', '酒', '茶', '叶', '根', '花', '草', '树', '林', '森',
        ])
        for c in list(self.common_surnames):
            if c in self.excluded_chars:
                self.common_surnames.remove(c)
        self.titles = ['先生', '女士', '同志', '教授', '医生', '老师', '律师', '经理', '局长', '处长', '主任', '校长', '院长', '会长', '社长', '书记', '主席', '总裁', '总监', '主管']
        self.org_suffixes = ['医院', '学校', '公司', '局', '处', '科', '部', '馆', '站', '所', '院', '会', '社', '厅', '委', '办', '署', '厅', '室', '队', '组']

    def _init_rules(self):
        """初始化所有脱敏规则"""

        # === 基础规则（部分可见格式） ===

        # 身份证号：显示前3位和后4位，中间用*填充
        self.rules.append(DesensitizationRule(
            "身份证号",
            r'\b(\d{3})\d{11}(\d{4})\b',
            "18位身份证号码",
            replacement_func=lambda m: m.group(1) + '*' * 11 + m.group(2)
        ))

        # 护照号码
        self.rules.append(DesensitizationRule(
            "护照号码",
            r'\b([A-Z])\d{8}\b',
            "字母开头+8位数字",
            replacement_func=lambda m: m.group(1) + '*' * 8
        ))

        # 统一社会信用代码：显示前3位和后4位
        self.rules.append(DesensitizationRule(
            "统一社会信用代码",
            r'\b([0-9A-Z]{3})\d{11}([0-9A-Z]{4})\b',
            "18位统一社会信用代码",
            replacement_func=lambda m: m.group(1) + '*' * 11 + m.group(2)
        ))

        # 电话号码：显示前3位和后4位
        self.rules.append(DesensitizationRule(
            "电话号码",
            r'\b(1[3-9]\d)(\d{4})(\d{4})\b',
            "11位手机号码",
            replacement_func=lambda m: m.group(1) + '****' + m.group(3)
        ))

        # 固话号码：***-*******
        self.rules.append(DesensitizationRule(
            "固话号码",
            r'\b(\d{3,4}-)?(\d{7,8})\b',
            "固话号码",
            replacement_func=lambda m: '***-*******'
        ))

        # QQ号
        self.rules.append(DesensitizationRule(
            "QQ号",
            r'\b([1-9]\d{4,9})\b',
            "5-10位QQ号码",
            replacement_func=lambda m: '*' * len(m.group(1))
        ))

        # 微信号
        self.rules.append(DesensitizationRule(
            "微信号",
            r'\b([a-zA-Z][a-zA-Z0-9_-]{6,})\b',
            "字母开头6位以上",
            replacement_func=lambda m: m.group(1)[0] + '*' * (len(m.group(1)) - 1)
        ))

        # 银行账号：显示后4位
        self.rules.append(DesensitizationRule(
            "银行账号",
            r'\b(\d{4})\d{9,12}(\d{4})\b',
            "13-19位银行账号",
            replacement_func=lambda m: '**** **** **** ' + m.group(2)
        ))

        # 金额
        self.rules.append(DesensitizationRule(
            "金额",
            r'¥?\d+(\.\d{2})?',
            "货币金额",
            replacement_func=lambda m: '¥' + 'X' * len(m.group(0).replace('¥', '').replace('.', ''))
        ))

        # 律师执业证编号：同身份证格式
        self.rules.append(DesensitizationRule(
            "律师执业证编号",
            r'\b(\d{3})\d{11}(\d{4})\b',
            "17位律师执业证号",
            replacement_func=lambda m: m.group(1) + '*' * 11 + m.group(2)
        ))

        # 政策文件编号
        self.rules.append(DesensitizationRule(
            "政策文件编号",
            r'\[?\d{4}\]?\d*号',
            "如：[2024]123号",
            replacement_func=lambda m: '[' + m.group(0).split('[')[-1].split(']')[0] + ']***号'
        ))

        # 裁判文书案号
        self.rules.append(DesensitizationRule(
            "裁判文书案号",
            r'\((\d{4})\)第\d+号',
            "如：（2024）第123号",
            replacement_func=lambda m: '（' + m.group(1) + '）第***号'
        ))

        # === 电子病例资料信息 ===
        self.rules.append(DesensitizationRule(
            "病例号",
            r'\b([Bb][Ll][Hh])-?(\d+)\b',
            "病例号BLH-123456",
            replacement_func=lambda m: m.group(1).upper() + '-***'
        ))

        self.rules.append(DesensitizationRule(
            "病案号",
            r'\b([Bb][Aa][HhRr])-?(\d+)\b',
            "病案号BAH/BAR-123456",
            replacement_func=lambda m: m.group(1).upper() + '-***'
        ))

        self.rules.append(DesensitizationRule(
            "门诊号",
            r'\b([Mm][Zz][Hh])-?(\d+)\b',
            "门诊号MZH-123456",
            replacement_func=lambda m: m.group(1).upper() + '-***'
        ))

        self.rules.append(DesensitizationRule(
            "住院号",
            r'\b([Zz][Yy][Hh])-?(\d+)\b',
            "住院号ZYH-123456",
            replacement_func=lambda m: m.group(1).upper() + '-***'
        ))

        self.rules.append(DesensitizationRule(
            "发票号",
            r'\b([Ff][Pp][Hh])-?(\d+)\b',
            "发票号FPH-123456",
            replacement_func=lambda m: m.group(1).upper() + '-***'
        ))

        self.rules.append(DesensitizationRule(
            "医保号",
            r'\b([Yy][Bb])-?(\d{6,})\b',
            "医保号YB-123456",
            replacement_func=lambda m: m.group(1).upper() + '-******'
        ))

        # 电子邮箱
        self.rules.append(DesensitizationRule(
            "电子邮箱",
            r'([a-zA-Z0-9_.+-]+)(@[\w.-]+\.[a-zA-Z]{2,})',
            "电子邮箱脱敏",
            replacement_func=lambda m: m.group(1)[0] + '***' + m.group(2)
        ))

        # === 地理与时间信息 ===
        self.rules.append(DesensitizationRule(
            "IP地址",
            r'(\d{1,3}\.\d{1,3}\.\d{1,3}\.)(\d{1,3})',
            "IP地址",
            replacement_func=lambda m: m.group(1) + '***'
        ))

        self.rules.append(DesensitizationRule(
            "邮编",
            r'\b(\d{6})\b',
            "6位邮政编码",
            replacement_func=lambda m: m.group(1)[:2] + '****'
        ))

        self.rules.append(DesensitizationRule(
            "日期",
            r'\d{4}年\d{1,2}月\d{1,2}日',
            "XXXX年XX月XX日",
            replacement_func=lambda m: 'XXXX年XX月XX日'
        ))

        # === 专有名词规则 ===
        # 人名
        self.rules.append(DesensitizationRule(
            "人名",
            r'',
            "人名脱敏",
            replacement_func=None
        ))

        # 称谓
        self.rules.append(DesensitizationRule(
            "称谓",
            r'',
            "称谓脱敏",
            replacement_func=None
        ))

        # 组织机构全称
        self.rules.append(DesensitizationRule(
            "组织机构全称",
            r'',
            "组织机构名称脱敏",
            replacement_func=None
        ))

        # 职位
        self.rules.append(DesensitizationRule(
            "职位",
            r'',
            "职位名称脱敏",
            replacement_func=None
        ))

        # 文件名称
        self.rules.append(DesensitizationRule(
            "文件名称",
            r'《[^》]+》',
            "文件名称脱敏",
            replacement_func=lambda m: '《***》'
        ))

        # 地址
        self.rules.append(DesensitizationRule(
            "地址",
            r'(省|市|区|县)[^\s，,。；;]{2,20}(路|街|道|巷|号)',
            "地址脱敏",
            replacement_func=lambda m: m.group(0)[0] + '***' + m.group(0)[-1]
        ))

    def set_rule_enabled(self, rule_name, enabled):
        """设置规则启用状态"""
        for rule in self.rules:
            if rule.name == rule_name:
                rule.enabled = enabled
                break

    def get_rule(self, rule_name):
        """获取指定规则"""
        for rule in self.rules:
            if rule.name == rule_name:
                return rule
        return None

    def redact_text(self, text):
        """对文本进行脱敏处理"""
        if not text:
            return text

        result = text

        # 应用所有启用的规则
        for rule in self.rules:
            if rule.enabled:
                result = rule.redact(result)

        # 姓名脱敏（基于常见姓氏）
        if self.get_rule("人名") and self.get_rule("人名").enabled:
            result = self._redact_names(result)

        # 称谓脱敏
        if self.get_rule("称谓") and self.get_rule("称谓").enabled:
            result = self._redact_titles(result)

        # 组织机构全称
        if self.get_rule("组织机构全称") and self.get_rule("组织机构全称").enabled:
            result = self._redact_orgs(result)

        # 职位脱敏
        if self.get_rule("职位") and self.get_rule("职位").enabled:
            result = self._redact_positions(result)

        # 文件名称
        if self.get_rule("文件名称") and self.get_rule("文件名称").enabled:
            result = self._redact_doc_titles(result)

        # 地址
        if self.get_rule("地址") and self.get_rule("地址").enabled:
            result = self._redact_addresses(result)

        return result

    def _redact_names(self, text):
        """对人名进行脱敏（仅在明确标签后出现时）"""
        # 姓名脱敏只在明确标签后出现时进行，避免误伤正常文本
        # 格式：保留姓，用*替代名字（如 张三 -> 张*）
        label_patterns = [
            (r'(姓名[：:]\s*)([一-龥]{2,4})', r'\1\2[0] + "*" * (len(m.group(2)) - 1)'),
            (r'(患者姓名[：:]\s*)([一-龥]{2,4})', r'\1\2[0] + "*" * (len(m.group(2)) - 1)'),
            (r'(病人姓名[：:]\s*)([一-龥]{2,4})', r'\1\2[0] + "*" * (len(m.group(2)) - 1)'),
            (r'(就诊人[：:]\s*)([一-龥]{2,4})', r'\1\2[0] + "*" * (len(m.group(2)) - 1)'),
            (r'(主送人[：:]\s*)([一-龥]{2,4})', r'\1\2[0] + "*" * (len(m.group(2)) - 1)'),
            (r'(起草人[：:]\s*)([一-龥]{2,4})', r'\1\2[0] + "*" * (len(m.group(2)) - 1)'),
            (r'(审核人[：:]\s*)([一-龥]{2,4})', r'\1\2[0] + "*" * (len(m.group(2)) - 1)'),
            (r'(批准人[：:]\s*)([一-龥]{2,4})', r'\1\2[0] + "*" * (len(m.group(2)) - 1)'),
            (r'(签发人[：:]\s*)([一-龥]{2,4})', r'\1\2[0] + "*" * (len(m.group(2)) - 1)'),
            (r'(负责人[：:]\s*)([一-龥]{2,4})', r'\1\2[0] + "*" * (len(m.group(2)) - 1)'),
            (r'(编写人[：:]\s*)([一-龥]{2,4})', r'\1\2[0] + "*" * (len(m.group(2)) - 1)'),
            (r'(校对[：:]\s*)([一-龥]{2,4})', r'\1\2[0] + "*" * (len(m.group(2)) - 1)'),
        ]

        # 使用lambda函数进行更精确的替换
        precise_patterns = [
            r'姓名[：:]\s*([一-龥]{2,4})',
            r'患者姓名[：:]\s*([一-龥]{2,4})',
            r'病人姓名[：:]\s*([一-龥]{2,4})',
            r'就诊人[：:]\s*([一-龥]{2,4})',
            r'主送人[：:]\s*([一-龥]{2,4})',
            r'起草人[：:]\s*([一-龥]{2,4})',
            r'审核人[：:]\s*([一-龥]{2,4})',
            r'批准人[：:]\s*([一-龥]{2,4})',
            r'签发人[：:]\s*([一-龥]{2,4})',
            r'负责人[：:]\s*([一-龥]{2,4})',
            r'编写人[：:]\s*([一-龥]{2,4})',
            r'校对[：:]\s*([一-龥]{2,4})',
        ]

        for pattern in precise_patterns:
            def make_replacer(p):
                def replacer(m):
                    name = m.group(1)
                    return name[0] + '*' * (len(name) - 1)
                return replacer
            text = re.sub(pattern, make_replacer(pattern), text)

        return text

    def _redact_titles(self, text):
        """对称谓进行脱敏"""
        for title in self.titles:
            pattern = title
            text = re.sub(re.escape(pattern), 'X' * len(pattern), text)
        return text

    def _redact_orgs(self, text):
        """对组织机构名称进行脱敏"""
        # 匹配各种机构后缀
        org_suffixes = '医院|学校|公司|局|处|科|部|馆|站|所|院|会|社|厅|委|办|署|室|队|组'

        # 模式1：明确前缀后的机构名（单位名称/报送单位等）
        explicit_patterns = [
            (rf'(单位名称[：:\s]+)([一-龥]{{2,10}})({org_suffixes})',
             lambda m: m.group(1) + m.group(2)[0] + '*' * (len(m.group(2)) - 1) + m.group(3)),
            (rf'(报送单位[：:\s]+)([一-龥]{{2,10}})({org_suffixes})',
             lambda m: m.group(1) + m.group(2)[0] + '*' * (len(m.group(2)) - 1) + m.group(3)),
            (rf'(主送单位[：:\s]+)([一-龥]{{2,10}})({org_suffixes})',
             lambda m: m.group(1) + m.group(2)[0] + '*' * (len(m.group(2)) - 1) + m.group(3)),
            (rf'(抄送单位[：:\s]+)([一-龥]{{2,10}})({org_suffixes})',
             lambda m: m.group(1) + m.group(2)[0] + '*' * (len(m.group(2)) - 1) + m.group(3)),
        ]

        for pattern, replacer in explicit_patterns:
            text = re.sub(pattern, replacer, text)

        # 模式2：通用机构名（卫生健康委、医院管理局等）
        # 格式：前缀 + 名称 + 机构类型后缀
        # 例如：市卫生健康委 -> 市****委
        generic_org_pattern = rf'([一-龥]{{1,6}})([一-龥]{{2,8}})({org_suffixes})'

        def mask_generic_org(m):
            prefix = m.group(1)  # 如"市"
            name = m.group(2)   # 如"卫生健康"
            suffix = m.group(3) # 如"委"
            if len(name) <= 1:
                return prefix + '*' + suffix
            return prefix + '*' * len(name) + suffix

        text = re.sub(generic_org_pattern, mask_generic_org, text)

        return text

    def _redact_positions(self, text):
        """对职位进行脱敏"""
        positions = ['局长', '处长', '主任', '校长', '院长', '会长', '社长', '书记', '主席', '总裁', '总监', '主管', '经理', '副职', '正职', '负责人']
        for pos in positions:
            pattern = re.escape(pos)
            text = re.sub(pattern, 'X' * len(pos), text)
        return text

    def _redact_doc_titles(self, text):
        """对文件名称进行脱敏（《》内的文本）"""
        pattern = r'《([^》]+)》'
        return re.sub(pattern, lambda m: '《' + 'X' * len(m.group(1)) + '》', text)

    def _redact_addresses(self, text):
        """对地址进行脱敏（仅在明确地址相关标签后出现时）"""
        # 明确地址标签后的地址才脱敏
        address_label_patterns = [
            r'(地址[：:\s]+)([^\s，,。\n]{5,50})',
            r'(家庭住址[：:\s]+)([^\s，,。\n]{5,50})',
            r'(现住址[：:\s]+)([^\s，,。\n]{5,50})',
            r'(户籍地址[：:\s]+)([^\s，,。\n]{5,50})',
        ]

        for pattern in address_label_patterns:
            def mask_addr(m):
                prefix = m.group(1)
                addr = m.group(2)
                # 保留前两个字符，其余用*替代
                if len(addr) <= 2:
                    return prefix + addr
                return prefix + addr[:2] + '*' * (len(addr) - 2)
            text = re.sub(pattern, mask_addr, text)

        return text

    def _is_chinese(self, char):
        """检查字符是否为汉字"""
        if not char:
            return False
        return '一' <= char <= '鿿'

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
        try:
            return self._redact_pdf_text_only(input_path, output_dir, filename)
        except Exception as e:
            return False, str(e)

    def _redact_pdf_text_only(self, input_path, output_dir, filename):
        """纯文本 PDF 处理"""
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


class DesensitizationApp:
    """主应用程序"""

    def __init__(self, root):
        self.root = root
        self.root.title("JHH 文档脱敏工具 V1.0")
        self.root.geometry("900x700")
        self.root.resizable(True, True)

        self.engine = DesensitizationEngine()
        self.input_files = []
        self.output_dir = StringVar(value="F:/项目/Claude Code/文档脱敏工具/Windows版本/output")

        # 规则复选框变量
        self.rule_vars = {}
        self._create_ui()

        self._check_dependencies()

    def _check_dependencies(self):
        """检查依赖库"""
        missing = []
        if not HAS_DOCX:
            missing.append("python-docx")
        if not HAS_OPENPYXL:
            missing.append("openpyxl")
        if not HAS_PYPDF:
            missing.append("pypdf")

        if missing:
            msg = f"缺少以下库，将无法处理对应格式：\n{', '.join(missing)}\n\n安装命令：\npip install {' '.join(missing)}"
            messagebox.showwarning("依赖警告", msg)

    def _create_ui(self):
        """创建界面"""
        # 标题
        title_frame = Frame(self.root, bg="#2c3e50", height=60)
        title_frame.pack(fill=X)
        title_frame.pack_propagate(False)

        title_label = Label(title_frame, text="文档脱敏工具 v1.0",
                           font=("Microsoft YaHei", 20, "bold"),
                           fg="white", bg="#2c3e50")
        title_label.pack(pady=15)

        # 主内容区 - 左右布局
        content_frame = Frame(self.root, padx=20, pady=10)
        content_frame.pack(fill=BOTH, expand=True)

        # 左侧：文件选择区
        left_frame = Frame(content_frame)
        left_frame.pack(side=LEFT, fill=BOTH, expand=True)

        Label(left_frame, text="已选择的文件：", font=("Microsoft YaHei", 11)).pack(anchor=W)

        list_frame = Frame(left_frame)
        list_frame.pack(fill=BOTH, expand=True, pady=5)

        scrollbar = Scrollbar(list_frame)
        scrollbar.pack(side=RIGHT, fill=Y)

        self.file_listbox = Listbox(list_frame, yscrollcommand=scrollbar.set,
                                   font=("Consolas", 10), height=8)
        self.file_listbox.pack(side=LEFT, fill=BOTH, expand=True)
        scrollbar.config(command=self.file_listbox.yview)

        btn_frame = Frame(left_frame)
        btn_frame.pack(fill=X, pady=5)

        Button(btn_frame, text="添加文件", command=self.add_files,
               bg="#3498db", fg="white", font=("Microsoft YaHei", 10)).pack(side=LEFT, padx=2)
        Button(btn_frame, text="添加文件夹", command=self.add_folder,
               bg="#3498db", fg="white", font=("Microsoft YaHei", 10)).pack(side=LEFT, padx=2)
        Button(btn_frame, text="清空列表", command=self.clear_files,
               bg="#e74c3c", fg="white", font=("Microsoft YaHei", 10)).pack(side=LEFT, padx=2)

        # 日志区
        log_frame = Frame(left_frame)
        log_frame.pack(fill=X, pady=(10, 0))

        Label(log_frame, text="处理日志：", font=("Microsoft YaHei", 10)).pack(anchor=W)
        self.log_text = scrolledtext.ScrolledText(log_frame, height=6,
                                                   font=("Consolas", 9),
                                                   state=DISABLED)
        self.log_text.pack(fill=X)

        # 右侧：设置区 - 脱敏类型选择面板
        right_frame = Frame(content_frame, width=380)
        right_frame.pack(side=RIGHT, fill=Y, padx=(10, 0))
        right_frame.pack_propagate(False)

        # 脱敏类型设置面板
        settings_frame = LabelFrame(right_frame, text=" 脱敏类型设置 ",
                                     font=("Microsoft YaHei", 11, "bold"),
                                     padx=5, pady=5)
        settings_frame.pack(fill=BOTH, expand=True)

        # 使用Canvas+Scrollbar实现滚动
        canvas_frame = Canvas(settings_frame, bg="#f5f5f5", highlightthickness=0)
        scrollbar_y = Scrollbar(settings_frame, orient="vertical", command=canvas_frame.yview)
        canvas_frame.configure(yscrollcommand=scrollbar_y.set)

        scrollbar_y.pack(side=RIGHT, fill=Y)
        canvas_frame.pack(side=LEFT, fill=BOTH, expand=True)

        # 内容Frame放在Canvas里
        content_frame = Frame(canvas_frame)
        canvas_frame.create_window((0, 0), window=content_frame, anchor=NW)

        def on_configure(event):
            canvas_frame.configure(scrollregion=canvas_frame.bbox("all"))
        content_frame.bind("<Configure>", on_configure)

        # 让右侧面板宽度固定，内容滚动
        def on_canvas_configure(event):
            canvas_frame.itemconfig(canvas_frame.create_window((0, 0), window=content_frame, anchor=NW), width=event.width-20)
        canvas_frame.bind("<Configure>", on_canvas_configure)

        # 号码类敏感信息
        Label(content_frame, text="号码类敏感信息", font=("Microsoft YaHei", 10, "bold"),
              fg="#2c3e50").grid(row=0, column=0, columnspan=2, sticky=W, pady=(5, 2), padx=5)

        number_rules = ["身份证号", "护照号码", "统一社会信用代码", "电话号码", "固话号码",
                       "QQ号", "微信号", "银行账号", "金额", "律师执业证编号",
                       "政策文件编号", "裁判文书案号"]
        for i, rule_name in enumerate(number_rules):
            var = BooleanVar(value=True)
            self.rule_vars[rule_name] = var
            cb = Checkbutton(content_frame, text=rule_name, variable=var,
                            font=("Microsoft YaHei", 9),
                            command=lambda rn=rule_name: self._on_rule_toggle(rn))
            cb.grid(row=i//2+1, column=i%2, sticky=W, padx=5, pady=1)

        # 电子病例资料信息
        row_start = len(number_rules)//2 + 2
        Label(content_frame, text="电子病例资料信息", font=("Microsoft YaHei", 10, "bold"),
              fg="#27ae60").grid(row=row_start, column=0, columnspan=2, sticky=W, pady=(10, 2), padx=5)

        emr_rules = ["病例号", "病案号", "门诊号", "住院号", "发票号", "医保号", "电子邮箱"]
        for i, rule_name in enumerate(emr_rules):
            var = BooleanVar(value=True)
            self.rule_vars[rule_name] = var
            cb = Checkbutton(content_frame, text=rule_name, variable=var,
                            font=("Microsoft YaHei", 9),
                            command=lambda rn=rule_name: self._on_rule_toggle(rn))
            cb.grid(row=row_start+1+i//2, column=i%2, sticky=W, padx=5, pady=1)

        # 专有名词
        row_start2 = row_start + len(emr_rules)//2 + 2
        Label(content_frame, text="专有名词", font=("Microsoft YaHei", 10, "bold"),
              fg="#2c3e50").grid(row=row_start2, column=0, columnspan=2, sticky=W, pady=(10, 2), padx=5)

        name_rules = ["人名", "称谓", "组织机构全称", "职位", "文件名称"]
        for i, rule_name in enumerate(name_rules):
            var = BooleanVar(value=True)
            self.rule_vars[rule_name] = var
            cb = Checkbutton(content_frame, text=rule_name, variable=var,
                            font=("Microsoft YaHei", 9),
                            command=lambda rn=rule_name: self._on_rule_toggle(rn))
            cb.grid(row=row_start2+1+i//2, column=i%2, sticky=W, padx=5, pady=1)

        # 地理与时间信息
        row_start3 = row_start2 + len(name_rules)//2 + 2
        Label(content_frame, text="地理与时间信息", font=("Microsoft YaHei", 10, "bold"),
              fg="#2c3e50").grid(row=row_start3, column=0, columnspan=2, sticky=W, pady=(10, 2), padx=5)

        geo_rules = ["地址", "邮编", "日期", "IP地址"]
        for i, rule_name in enumerate(geo_rules):
            var = BooleanVar(value=True)
            self.rule_vars[rule_name] = var
            cb = Checkbutton(content_frame, text=rule_name, variable=var,
                            font=("Microsoft YaHei", 9),
                            command=lambda rn=rule_name: self._on_rule_toggle(rn))
            cb.grid(row=row_start3+1+i//2, column=i%2, sticky=W, padx=5, pady=1)

        # 输出目录
        output_frame = Frame(right_frame)
        output_frame.pack(fill=X, pady=5)

        Label(output_frame, text="输出目录：", font=("Microsoft YaHei", 11)).pack(anchor=W)
        dir_frame = Frame(output_frame)
        dir_frame.pack(fill=X, pady=5)

        Entry(dir_frame, textvariable=self.output_dir,
              font=("Consolas", 9)).pack(side=LEFT, fill=X, expand=True)
        Button(dir_frame, text="浏览", command=self.browse_output_dir,
               font=("Microsoft YaHei", 9)).pack(side=LEFT, padx=2)

        # 进度条
        self.progress = Progressbar(output_frame, mode='determinate')
        self.progress.pack(fill=X, pady=5)

        self.status_label = Label(output_frame, text="就绪", fg="#7f8c8d")
        self.status_label.pack()

        # 底部：开始按钮
        bottom_frame = Frame(self.root, padx=20, pady=15)
        bottom_frame.pack(fill=X)

        self.start_btn = Button(bottom_frame, text="开始脱敏处理",
                                command=self.start_process,
                                bg="#27ae60", fg="white",
                                font=("Microsoft YaHei", 14, "bold"),
                                height=2)
        self.start_btn.pack(fill=X)

    def _on_rule_toggle(self, rule_name):
        """规则复选框切换"""
        var = self.rule_vars.get(rule_name)
        if var:
            enabled = var.get()
            self.engine.set_rule_enabled(rule_name, enabled)

    def _log(self, message):
        """添加日志"""
        self.log_text.config(state=NORMAL)
        timestamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.insert(END, f"[{timestamp}] {message}\n")
        self.log_text.see(END)
        self.log_text.config(state=DISABLED)

    def add_files(self):
        """添加文件"""
        files = filedialog.askopenfilenames(
            title="选择文件",
            filetypes=[
                ("所有支持文件", "*.txt *.docx *.xlsx *.xls *.pdf"),
                ("文本文件", "*.txt"),
                ("Word文档", "*.docx"),
                ("Excel表格", "*.xlsx *.xls"),
                ("PDF文档", "*.pdf"),
                ("所有文件", "*.*")
            ]
        )
        if files:
            for f in files:
                if f not in self.input_files:
                    self.input_files.append(f)
                    self.file_listbox.insert(END, f)
            self._log(f"添加了 {len(files)} 个文件")

    def add_folder(self):
        """添加文件夹"""
        folder = filedialog.askdirectory(title="选择文件夹")
        if folder:
            count = 0
            for root, dirs, files in os.walk(folder):
                for file in files:
                    if file.endswith(('.txt', '.docx', '.xlsx', '.xls', '.pdf')):
                        filepath = os.path.join(root, file)
                        if filepath not in self.input_files:
                            self.input_files.append(filepath)
                            self.file_listbox.insert(END, filepath)
                            count += 1
            self._log(f"添加了文件夹 '{folder}' 中的 {count} 个文件")

    def clear_files(self):
        """清空文件列表"""
        self.input_files.clear()
        self.file_listbox.delete(0, END)
        self._log("已清空文件列表")

    def browse_output_dir(self):
        """选择输出目录"""
        folder = filedialog.askdirectory(title="选择输出目录")
        if folder:
            self.output_dir.set(folder)

    def start_process(self):
        """开始处理"""
        if not self.input_files:
            messagebox.showwarning("提示", "请先添加要脱敏的文件")
            return

        output_dir = self.output_dir.get()
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)

        self.start_btn.config(state=DISABLED, text="处理中...")

        thread = threading.Thread(target=self._process_files, args=(output_dir,))
        thread.daemon = True
        thread.start()

    def _process_files(self, output_dir):
        """处理文件（后台线程）"""
        total = len(self.input_files)
        success = 0
        failed = 0

        for i, filepath in enumerate(self.input_files):
            self.root.after(0, self._log, f"正在处理: {os.path.basename(filepath)}")

            ok, result = self.engine.redact_file(filepath, output_dir)

            if ok:
                success += 1
                self.root.after(0, self._log, f"完成: {os.path.basename(filepath)}")
            else:
                failed += 1
                self.root.after(0, self._log, f"失败: {os.path.basename(filepath)} - {result}")

            progress = (i + 1) / total * 100
            self.root.after(0, self._update_progress, progress)

        self.root.after(0, self._process_complete, success, failed, output_dir)

    def _update_progress(self, value):
        """更新进度条"""
        self.progress['value'] = value

    def _process_complete(self, success, failed, output_dir):
        """处理完成"""
        self.start_btn.config(state=NORMAL, text="开始脱敏处理")
        self.progress['value'] = 0
        self.status_label.config(text=f"完成！成功: {success}, 失败: {failed}", fg="#27ae60")

        msg = f"处理完成！\n\n成功: {success} 个文件\n失败: {failed} 个文件\n\n输出目录: {output_dir}"
        messagebox.showinfo("完成", msg)
        self._log(f"=== 处理完成 ===")


def main():
    """主函数"""
    root = Tk()
    app = DesensitizationApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
