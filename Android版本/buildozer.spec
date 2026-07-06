[app]

# 应用标题
title = 文档脱敏工具

# 应用包名
package.name = docredact

# 应用ID
package.domain = com.docredact

# 应用版本
version = 1.0

# 支持的平台
platform.android.api = 33

# 源码目录
source.dir = .

# 需要排除的目录
排除  = .git, .idea, __pycache__, *.pyc, *.pyo

# 依赖库
requirements = python3, kivy, docx, openpyxl, pypdf

# 窗口配置
fullscreen = 0

# Android 权限
android.permissions = READ_EXTERNAL_STORAGE, WRITE_EXTERNAL_STORAGE

# 图标（可选）
# icon.filename = icon.png

# 启动画面（可选）
# android.presplash_color = #FFFFFF

# 构建模式
build_mode = release

# Release 签名配置（需要自行配置）
# android.release_keystore = your.keystore
# android.release_keyalias = your_alias
# android.release_keyalias_password = your_password
# android.release_keystore_passwords = your_keystore_password

[buildozer]

# 日志级别
log_level = 2

# 显示构建输出
show_build_output = True

# 允许 pip 下载
allow_pip_download = True
