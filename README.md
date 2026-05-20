# MarkdownReader - 免费 Markdown 阅读与编辑器

[![License](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![Python](https://img.shields.io/badge/python-3.9+-blue.svg)](https://www.python.org)
[![PySide6](https://img.shields.io/badge/PySide6-6.0+-green.svg)](https://doc.qt.io/qtforpython/)

一个免费、开源、轻量级的 Markdown 阅读与编辑工具，基于 PySide6 开发，支持实时预览、PDF 导出、表格渲染等功能。

---

## 📋 目录

- [功能特性](#功能特性)
- [应用场景](#应用场景)
- [安装使用](#安装使用)
- [截图](#截图)
- [技术栈](#技术栈)
- [贡献](#贡献)
- [许可证](#许可证)

---

## ✨ 功能特性

### 1. Markdown 编辑
- **实时预览**：左侧编辑，右侧实时渲染预览
- **语法高亮**：支持 Markdown 语法高亮显示
- **表格支持**：完整支持 Markdown 表格渲染（Github Flavored Markdown）
- **快捷键**：常用操作支持快捷键（Ctrl+S 保存、Ctrl+B 加粗等）

### 2. 文件管理
- **打开文件**：支持打开本地 `.md` 文件
- **保存文件**：编辑后一键保存
- **另存为**：支持将文件保存到其他位置
- **最近文件**：快速访问最近打开的文件（规划中）

### 3. 导出功能
- **导出 PDF**：将 Markdown 文档导出为 PDF 文件（基于 reportlab）
- **保留格式**：导出时保留标题、段落、列表、代码块等格式
- **中文支持**：完美支持中文字符（使用 reportlab 内置中文字体）

### 4. 阅读体验
- **清爽界面**：简洁的 UI 设计，专注内容阅读
- **字体调整**：支持调整阅读区字体大小
- **行高调整**：可自定义行高，提升阅读舒适度
- **暗色模式**：支持暗色主题（规划中）

### 5. 其他功能
- **搜索替换**：在文档内快速搜索和替换文本（规划中）
- **多标签页**：同时打开多个文档（规划中）
- **自动保存**：定时自动保存，防止内容丢失（规划中）

---

## 🎯 应用场景

### 1. 学生与研究人员
- **笔记整理**：用 Markdown 记笔记，结构清晰，易于整理
- **论文写作**：支持导出 PDF，方便提交作业或论文草稿
- **文献管理**：结合表格功能，管理参考文献和笔记
- **课堂笔记**：快速记录课堂内容，实时预览排版效果

### 2. 软件开发人员
- **README 编写**：为 GitHub 项目编写精美的 README 文档
- **技术文档**：撰写 API 文档、使用说明、技术博客
- **代码笔记**：记录代码片段和学习笔记，支持代码块高亮
- **项目规划**：用 Markdown 列出需求、TODO、里程碑

### 3. 写作爱好者
- **文章创作**：专注写作，不受格式干扰
- **博客撰写**：支持导出为 HTML 或 PDF，直接发布
- **小说创作**：管理章节，快速跳转和编辑
- **剧本写作**：用 Markdown 格式写剧本，简洁高效

### 4. 办公文档处理
- **会议纪要**：快速记录会议内容，导出 PDF 分享
- **项目报告**：用 Markdown 写报告，导出 PDF 提交
- **知识库**：建立个人或团队的知识库系统
- **邮件模板**：用 Markdown 写邮件模板，格式统一

### 5. 个人知识管理
- **日记记录**：每日记录，支持日期分类
- **读书笔记**：记录读书心得，支持引用和注释
- **学习计划**：制定学习计划，跟踪进度
- **快速备忘录**：随手记录想法，支持搜索

---

## 🚀 安装使用

### 方法一：下载绿色版（推荐）
1. 前往 [Releases](https://github.com/yangyql12/MarkdownReader/releases) 页面
2. 下载最新版本的 `MarkdownReader.zip`
3. 解压到任意目录
4. 双击 `MarkdownReader.exe` 即可使用（无需安装）

### 方法二：从源码运行
1. 克隆仓库：
   ```bash
   git clone https://github.com/yangyql12/MarkdownReader.git
   cd MarkdownReader
   ```

2. 安装依赖：
   ```bash
   pip install -r requirements.txt
   ```

3. 运行程序：
   ```bash
   python md_reader.py
   ```

### 方法三：自行打包
1. 安装 PyInstaller：
   ```bash
   pip install pyinstaller
   ```

2. 执行打包命令：
   ```bash
   pyinstaller -y -w -n MarkdownReader md_reader.py
   ```

3. 打包完成后，exe 位于 `dist\MarkdownReader\MarkdownReader.exe`

---

## 📸 截图

（待补充：程序运行截图）

---

## 🛠 技术栈

- **Python 3.9+**
- **PySide6**：Qt 绑定，用于 GUI
- **mistune**：Markdown 解析器（支持 GFM 表格）
- **reportlab**：PDF 生成库
- **PyInstaller**：打包工具

---

## 🤝 贡献

欢迎提交 Issue 和 Pull Request！

1. Fork 本仓库
2. 创建你的特性分支 (`git checkout -b feature/AmazingFeature`)
3. 提交你的修改 (`git commit -m 'Add some AmazingFeature'`)
4. 推送到分支 (`git push origin feature/AmazingFeature`)
5. 打开一个 Pull Request

---

## 📝 许可证

本项目采用 MIT 许可证 - 详见 [LICENSE](LICENSE) 文件。

---

## 🙏 致谢

- [PySide6](https://doc.qt.io/qtforpython/) - GUI 框架
- [mistune](https://mistune.readthedocs.io/) - Markdown 解析
- [reportlab](https://www.reportlab.com/) - PDF 生成

---

## 📧 联系方式

- GitHub: [@yangyql12](https://github.com/yangyql12)
- Email: yangqilin@gzhmu.edu.cn
---

**如果这个项目对你有帮助，请给它一个 ⭐️**
