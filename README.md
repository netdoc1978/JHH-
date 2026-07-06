# JHH 文档脱敏工具

本地单机文档脱敏处理工具，支持 Word、Excel、PDF、TXT 等格式。

## 功能特点

- ✅ 单文件/批量文档脱敏
- ✅ 支持 Word(.docx)、Excel(.xlsx)、PDF、TXT 格式
- ✅ 可选的脱敏类型设置
- ✅ 掩码式脱敏，保留部分可见信息

## 脱敏类型

### 号码类敏感信息
- 身份证号、护照号码、统一社会信用代码
- 电话号码、固话号码、QQ号、微信号
- 银行账号、金额、律师执业证编号
- 政策文件编号、裁判文书案号

### 电子病例资料信息
- 病例号、病案号、门诊号、住院号
- 发票号、医保号、电子邮箱

### 专有名词
- 人名、称谓、组织机构全称、职位、文件名称

### 地理与时间信息
- 地址、邮编、日期、IP地址

## 使用方法

### Windows 版本
直接运行 `JHH文档脱敏工具.exe` 即可。

### 从源码运行
```bash
cd Windows版本
pip install -r requirements.txt
python doc_redact.py
```

## 脱敏格式示例

| 类型 | 原文 | 脱敏后 |
|------|------|--------|
| 身份证 | 110101199001011234 | 110***********1234 |
| 手机号 | 13812345678 | 138****5678 |
| 银行卡 | 6222021234567890123 | **** **** **** 1234 |
| 邮箱 | test@example.com | t***@example.com |
| 病例号 | BLH-123456 | BLH-*** |

## 项目结构

```
文档脱敏工具/
├── Windows版本/          # Windows 桌面程序
│   ├── JHH文档脱敏工具.exe  # 可执行文件
│   ├── doc_redact.py     # 源代码
│   └── requirements.txt   # Python 依赖
│
├── Android版本/          # Android 手机程序（待完善）
└── README.md
```

## 技术栈

- Python 3.x
- Tkinter (GUI)
- PyMuPDF (PDF处理)
- python-docx (Word处理)
- openpyxl (Excel处理)
- OpenCV (图像处理)

## 许可证

MIT License
