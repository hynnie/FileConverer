#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF/Word 文件转换工具
支持 PDF <-> Word 相互转换
作者: Matrix Agent
"""

import sys
import os
from pathlib import Path
from typing import Optional
from datetime import datetime

try:
    from PyQt6.QtWidgets import (
        QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
        QLabel, QPushButton, QFileDialog, QComboBox, QLineEdit, QFrame,
        QMessageBox, QProgressBar, QRadioButton, QButtonGroup, QGroupBox,
        QGridLayout, QSizePolicy
    )
    from PyQt6.QtCore import Qt, QSize, pyqtSignal, QThread, QMimeData, QRect
    from PyQt6.QtGui import (
        QIcon, QFont, QPixmap, QDragEnterEvent, QDropEvent, QColor, QPalette, QPainter
    )
except ImportError:
    print("正在安装 PyQt6...")
    os.system("pip install PyQt6 -q")
    from PyQt6.QtWidgets import (
        QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
        QLabel, QPushButton, QFileDialog, QComboBox, QLineEdit, QFrame,
        QMessageBox, QProgressBar, QRadioButton, QButtonGroup, QGroupBox,
        QGridLayout, QSizePolicy
    )
    from PyQt6.QtCore import Qt, QSize, pyqtSignal, QThread, QMimeData, QRect
    from PyQt6.QtGui import (
        QIcon, QFont, QPixmap, QDragEnterEvent, QDropEvent, QColor, QPalette, QPainter
    )

try:
    from docx import Document
    from docx.shared import Pt, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
except ImportError:
    print("正在安装 python-docx...")
    os.system("pip install python-docx -q")
    from docx import Document
    from docx.shared import Pt, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn

try:
    from reportlab.lib.pagesizes import letter, A4
    from reportlab.pdfgen import canvas
    from reportlab.lib import colors
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
except ImportError:
    print("正在安装 reportlab...")
    os.system("pip install reportlab -q")
    from reportlab.lib.pagesizes import letter, A4
    from reportlab.pdfgen import canvas
    from reportlab.lib import colors
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle

try:
    import fitz  # PyMuPDF
except ImportError:
    print("正在安装 PyMuPDF...")
    os.system("pip install pymupdf -q")
    import fitz


class ConversionThread(QThread):
    """后台转换线程，避免界面卡顿"""
    
    progress_update = pyqtSignal(int)
    status_update = pyqtSignal(str)
    conversion_complete = pyqtSignal(bool, str)
    
    def __init__(self, conversion_type: str, input_file: str, output_file: str):
        super().__init__()
        self.conversion_type = conversion_type
        self.input_file = input_file
        self.output_file = output_file
    
    def run(self):
        try:
            self.status_update.emit(f"正在转换文件...")
            
            if self.conversion_type == "pdf_to_word":
                self._pdf_to_word()
            else:
                self._word_to_pdf()
            
            self.conversion_complete.emit(True, self.output_file)
            
        except Exception as e:
            self.conversion_complete.emit(False, str(e))
    
    def _pdf_to_word(self):
        """PDF转Word"""
        doc = Document()
        
        # 读取PDF文件
        pdf_doc = fitz.open(self.input_file)
        total_pages = len(pdf_doc)
        
        for page_num, page in enumerate(pdf_doc):
            self.progress_update.emit(int((page_num + 1) / total_pages * 100))
            self.status_update.emit(f"正在处理第 {page_num + 1}/{total_pages} 页...")
            
            # 获取文本
            text = page.get_text()
            if text.strip():
                # 添加段落
                for paragraph in text.split('\n'):
                    if paragraph.strip():
                        p = doc.add_paragraph()
                        p.add_run(paragraph.strip())
            
            # 处理表格
            tables = page.find_tables()
            for table in tables:
                if table:
                    extracted_data = table.extract()
                    if extracted_data:
                        num_rows = len(extracted_data)
                        num_cols = len(extracted_data[0]) if extracted_data and len(extracted_data) > 0 and extracted_data[0] else 0
                        if num_rows > 0 and num_cols > 0:
                            t = doc.add_table(rows=num_rows, cols=num_cols)
                            t.style = 'Table Grid'

                            for row_idx, row_data in enumerate(extracted_data):
                                row = t.rows[row_idx].cells
                                for col_idx, cell_data in enumerate(row_data):
                                    if col_idx < len(row):
                                        row[col_idx].text = str(cell_data) if cell_data else ""
        
        pdf_doc.close()
        doc.save(self.output_file)
    
    def _word_to_pdf(self):
        """Word转PDF"""
        # 读取Word文档
        doc = Document(self.input_file)
        
        # 创建PDF
        doc_template = SimpleDocTemplate(
            self.output_file,
            pagesize=A4,
            rightMargin=72,
            leftMargin=72,
            topMargin=72,
            bottomMargin=72
        )
        
        # 获取样式
        styles = getSampleStyleSheet()
        
        # 自定义样式
        title_style = ParagraphStyle(
            'CustomTitle',
            parent=styles['Heading1'],
            fontSize=18,
            spaceAfter=20,
            alignment=1  # 居中
        )
        
        normal_style = ParagraphStyle(
            'CustomNormal',
            parent=styles['Normal'],
            fontSize=11,
            spaceAfter=12,
            leading=14
        )
        
        # 构建PDF内容
        story = []
        
        for para in doc.paragraphs:
            text = para.text.strip()
            if not text:
                continue
            
            # 检查段落样式
            style_name = para.style.name if para.style else 'Normal'
            
            if 'Title' in style_name or 'Heading 1' in style_name:
                story.append(Paragraph(text, title_style))
            elif 'Heading' in style_name:
                heading_style = ParagraphStyle(
                    'CustomHeading',
                    parent=styles['Heading2'],
                    fontSize=14,
                    spaceAfter=15
                )
                story.append(Paragraph(text, heading_style))
            else:
                story.append(Paragraph(text, normal_style))
            
            story.append(Spacer(1, 12))
        
        # 处理表格
        for table in doc.tables:
            table_data = []
            for row in table.rows:
                row_data = []
                for cell in row.cells:
                    cell_text = ""
                    for para in cell.paragraphs:
                        cell_text += para.text + "\n"
                    row_data.append(cell_text.strip())
                table_data.append(row_data)
            
            if table_data:
                # 创建表格
                pdf_table = Table(table_data)
                pdf_table.setStyle(TableStyle([
                    ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
                    ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                    ('ALIGN', (0, 0), (-1, -1), 'LEFT'),
                    ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                    ('FONTSIZE', (0, 0), (-1, -1), 10),
                    ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
                    ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
                    ('GRID', (0, 0), (-1, -1), 1, colors.black),
                ]))
                story.append(Spacer(1, 20))
                story.append(pdf_table)
        
        # 添加标题页
        story.insert(0, Paragraph("转换文档", title_style))
        story.insert(1, Spacer(1, 30))
        
        doc_template.build(story)


class FileConverterApp(QMainWindow):
    """主应用程序类"""
    
    def __init__(self):
        super().__init__()
        self.input_file: Optional[str] = None
        self.output_file: Optional[str] = None
        self.conversion_type = "pdf_to_word"  # 默认PDF转Word
        self.conversion_thread: Optional[ConversionThread] = None
        
        self.init_ui()
    
    def init_ui(self):
        """初始化用户界面"""
        self.setWindowTitle("PDF/Word 文件转换工具")
        self.setMinimumSize(700, 550)
        self.setMaximumSize(900, 700)
        self.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Expanding)
        
        # 设置应用图标和样式
        self.set_app_icon()
        self.apply_styles()
        
        # 创建主窗口部件
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        
        # 主布局
        main_layout = QVBoxLayout(central_widget)
        main_layout.setSpacing(15)
        main_layout.setContentsMargins(20, 20, 20, 20)
        
        # 标题
        title_label = QLabel("PDF/Word 文件转换工具")
        title_label.setObjectName("titleLabel")
        title_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        main_layout.addWidget(title_label)
        
        # 转换类型选择
        type_group = self.create_conversion_type_group()
        main_layout.addWidget(type_group)
        
        # 文件选择区域
        file_group = self.create_file_selection_group()
        main_layout.addWidget(file_group)
        
        # 输出设置区域
        output_group = self.create_output_settings_group()
        main_layout.addWidget(output_group)
        
        # 进度条
        self.create_progress_section(main_layout)
        
        # 按钮区域
        button_layout = self.create_button_section()
        main_layout.addLayout(button_layout)
        
        # 状态栏
        self.statusBar().showMessage("准备就绪，请选择要转换的文件")
    
    def set_app_icon(self):
        """设置应用图标"""
        # 创建一个简单的图标
        pixmap = QPixmap(64, 64)
        pixmap.fill(Qt.GlobalColor.transparent)
        
        painter = QPainter(pixmap)
        painter.setPen(QColor(66, 133, 244))
        painter.setBrush(QColor(66, 133, 244))
        painter.drawRect(10, 10, 44, 44)
        painter.setPen(QColor(255, 255, 255))
        painter.setFont(QFont("Arial", 24, QFont.Weight.Bold))
        painter.drawText(QRect(10, 10, 44, 44), Qt.AlignmentFlag.AlignCenter, "<->")
        painter.end()
        
        self.setWindowIcon(QIcon(pixmap))
    
    def apply_styles(self):
        """应用样式"""
        style = """
        QMainWindow {
            background-color: #f5f5f5;
        }
        
        QWidget {
            font-family: 'Microsoft YaHei', 'Segoe UI', Arial;
            font-size: 12px;
        }
        
        #titleLabel {
            font-size: 24px;
            font-weight: bold;
            color: #2c3e50;
            padding: 10px;
            background-color: transparent;
        }
        
        QGroupBox {
            font-weight: bold;
            border: 2px solid #3498db;
            border-radius: 8px;
            margin-top: 10px;
            padding-top: 10px;
            background-color: white;
        }
        
        QGroupBox::title {
            subcontrol-origin: margin;
            left: 10px;
            padding: 0 10px;
            color: #3498db;
        }
        
        QRadioButton {
            spacing: 8px;
            padding: 8px;
            border-radius: 4px;
            background-color: transparent;
        }
        
        QRadioButton:hover {
            background-color: #ecf0f1;
        }
        
        QLabel {
            color: #34495e;
        }
        
        QPushButton {
            background-color: #3498db;
            color: white;
            border: none;
            padding: 12px 24px;
            border-radius: 6px;
            font-weight: bold;
            min-width: 120px;
        }
        
        QPushButton:hover {
            background-color: #2980b9;
        }
        
        QPushButton:pressed {
            background-color: #1a5276;
        }
        
        QPushButton:disabled {
            background-color: #bdc3c7;
            color: #7f8c8d;
        }
        
        QLineEdit {
            padding: 10px;
            border: 2px solid #bdc3c7;
            border-radius: 6px;
            background-color: white;
            selection-background-color: #3498db;
        }
        
        QLineEdit:focus {
            border-color: #3498db;
        }
        
        QComboBox {
            padding: 10px;
            border: 2px solid #bdc3c7;
            border-radius: 6px;
            background-color: white;
            min-width: 150px;
        }
        
        QComboBox:focus {
            border-color: #3498db;
        }
        
        QProgressBar {
            border: 2px solid #bdc3c7;
            border-radius: 6px;
            text-align: center;
            background-color: white;
        }
        
        QProgressBar::chunk {
            background-color: #3498db;
            border-radius: 4px;
        }
        
        #dropZone {
            border: 3px dashed #3498db;
            border-radius: 10px;
            background-color: #ecf0f1;
            min-height: 120px;
            color: #2c3e50;
        }
        
        #dropZone[dragOver="true"] {
            border-color: #e74c3c;
            background-color: #fadbd8;
        }
        
        #fileInfo {
            background-color: #3498db;
            color: white;
            padding: 10px;
            border-radius: 6px;
        }
        """
        
        self.setStyleSheet(style)
    
    def create_conversion_type_group(self) -> QGroupBox:
        """创建转换类型选择组"""
        group = QGroupBox("转换类型")
        layout = QHBoxLayout()
        layout.setSpacing(20)
        
        # 按钮组
        self.type_button_group = QButtonGroup()
        
        # PDF转Word
        pdf_to_word_radio = QRadioButton("PDF 转 Word (.docx)")
        pdf_to_word_radio.setChecked(True)
        pdf_to_word_radio.toggled.connect(lambda: self.on_conversion_type_changed("pdf_to_word"))
        self.type_button_group.addButton(pdf_to_word_radio)
        layout.addWidget(pdf_to_word_radio)
        
        # Word转PDF
        word_to_pdf_radio = QRadioButton("Word 转 PDF")
        word_to_pdf_radio.toggled.connect(lambda: self.on_conversion_type_changed("word_to_pdf"))
        self.type_button_group.addButton(word_to_pdf_radio)
        layout.addWidget(word_to_pdf_radio)
        
        layout.addStretch()
        group.setLayout(layout)
        
        return group
    
    def create_file_selection_group(self) -> QGroupBox:
        """创建文件选择组"""
        group = QGroupBox("文件选择")
        layout = QVBoxLayout()
        layout.setSpacing(15)
        
        # 拖放区域
        self.drop_zone = DropZoneWidget()
        self.drop_zone.file_dropped.connect(self.on_file_dropped)
        layout.addWidget(self.drop_zone)
        
        # 文件信息显示
        self.file_info_label = QLabel("未选择文件")
        self.file_info_label.setObjectName("fileInfo")
        self.file_info_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.file_info_label.setWordWrap(True)
        layout.addWidget(self.file_info_label)
        
        # 手动选择按钮
        browse_button = QPushButton("浏览文件...")
        browse_button.clicked.connect(self.browse_file)
        browse_button.setMaximumWidth(200)
        layout.addWidget(browse_button, alignment=Qt.AlignmentFlag.AlignCenter)
        
        group.setLayout(layout)
        
        return group
    
    def create_output_settings_group(self) -> QGroupBox:
        """创建输出设置组"""
        group = QGroupBox("输出设置")
        layout = QGridLayout()
        layout.setSpacing(15)
        
        # 输出目录标签
        output_dir_label = QLabel("输出目录:")
        layout.addWidget(output_dir_label, 0, 0)
        
        # 输出目录选择
        self.output_dir_edit = QLineEdit()
        self.output_dir_edit.setPlaceholderText("默认与源文件同目录")
        self.output_dir_edit.setText(str(Path.home()))
        layout.addWidget(self.output_dir_edit, 0, 1)
        
        # 浏览输出目录按钮
        browse_output_button = QPushButton("浏览")
        browse_output_button.clicked.connect(self.browse_output_directory)
        browse_output_button.setMaximumWidth(100)
        layout.addWidget(browse_output_button, 0, 2)
        
        # 输出文件名标签
        output_name_label = QLabel("输出文件名:")
        layout.addWidget(output_name_label, 1, 0)
        
        # 输出文件名输入
        self.output_name_edit = QLineEdit()
        self.output_name_edit.setPlaceholderText("默认使用原文件名")
        layout.addWidget(self.output_name_edit, 1, 1, 1, 2)
        
        group.setLayout(layout)
        
        return group
    
    def create_progress_section(self, parent_layout):
        """创建进度显示区域"""
        # 进度标签
        self.progress_label = QLabel("就绪")
        self.progress_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        parent_layout.addWidget(self.progress_label)
        
        # 进度条
        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.progress_bar.setVisible(False)
        parent_layout.addWidget(self.progress_bar)
    
    def create_button_section(self) -> QHBoxLayout:
        """创建按钮区域"""
        layout = QHBoxLayout()
        layout.setSpacing(20)
        
        # 转换按钮
        self.convert_button = QPushButton("开始转换")
        self.convert_button.clicked.connect(self.start_conversion)
        self.convert_button.setEnabled(False)
        layout.addWidget(self.convert_button)
        
        # 清空按钮
        clear_button = QPushButton("清空")
        clear_button.clicked.connect(self.clear_all)
        clear_button.setMaximumWidth(100)
        layout.addWidget(clear_button)
        
        # 关于按钮
        about_button = QPushButton("关于")
        about_button.clicked.connect(self.show_about)
        about_button.setMaximumWidth(80)
        layout.addWidget(about_button)
        
        layout.addStretch()
        
        return layout
    
    def on_conversion_type_changed(self, conversion_type: str):
        """转换类型改变时的处理"""
        self.conversion_type = conversion_type
        
        # 更新提示信息
        if self.input_file:
            self.update_file_info()
    
    def browse_file(self):
        """浏览选择文件"""
        if self.conversion_type == "pdf_to_word":
            file_filter = "PDF文件 (*.pdf);;所有文件 (*.*)"
            title = "选择要转换的PDF文件"
        else:
            file_filter = "Word文件 (*.docx);;所有文件 (*.*)"
            title = "选择要转换的Word文件"
        
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            title,
            "",
            file_filter
        )
        
        if file_path:
            self.set_input_file(file_path)
    
    def browse_output_directory(self):
        """浏览选择输出目录"""
        directory = QFileDialog.getExistingDirectory(
            self,
            "选择输出目录",
            self.output_dir_edit.text()
        )
        
        if directory:
            self.output_dir_edit.setText(directory)
    
    def set_input_file(self, file_path: str):
        """设置输入文件"""
        self.input_file = file_path
        self.update_file_info()
        self.convert_button.setEnabled(True)
    
    def update_file_info(self):
        """更新文件信息显示"""
        if not self.input_file:
            return
        
        file_path = Path(self.input_file)
        file_size = file_path.stat().st_size
        
        # 格式化文件大小
        if file_size < 1024:
            size_str = f"{file_size} B"
        elif file_size < 1024 * 1024:
            size_str = f"{file_size / 1024:.1f} KB"
        else:
            size_str = f"{file_size / (1024 * 1024):.1f} MB"
        
        # 构造提示文本
        if self.conversion_type == "pdf_to_word":
            info_text = f"文件: {file_path.name}\n路径: {file_path.parent}\n大小: {size_str}\n将转换为 Word (.docx) 格式"
        else:
            info_text = f"文件: {file_path.name}\n路径: {file_path.parent}\n大小: {size_str}\n将转换为 PDF 格式"
        
        self.file_info_label.setText(info_text)
        self.statusBar().showMessage(f"已选择文件: {file_path.name}")
    
    def on_file_dropped(self, file_path: str):
        """处理拖放的文件"""
        # 验证文件类型
        file_ext = Path(file_path).suffix.lower()
        
        if self.conversion_type == "pdf_to_word":
            if file_ext != ".pdf":
                QMessageBox.warning(
                    self,
                    "文件类型错误",
                    f"PDF转Word模式需要选择PDF文件，但您选择的是{file_ext}文件。"
                )
                return
        else:
            if file_ext != ".docx":
                QMessageBox.warning(
                    self,
                    "文件类型错误",
                    f"Word转PDF模式需要选择Word文件，但您选择的是{file_ext}文件。"
                )
                return
        
        self.set_input_file(file_path)
    
    def start_conversion(self):
        """开始转换"""
        if not self.input_file:
            QMessageBox.warning(self, "警告", "请先选择要转换的文件！")
            return
        
        # 生成输出文件路径
        input_path = Path(self.input_file)
        
        # 确定输出目录
        output_dir = self.output_dir_edit.text().strip()
        if not output_dir:
            output_dir = str(input_path.parent)
        
        output_dir = Path(output_dir)
        if not output_dir.exists():
            QMessageBox.warning(self, "警告", f"输出目录不存在: {output_dir}")
            return
        
        # 确定输出文件名
        output_name = self.output_name_edit.text().strip()
        if not output_name:
            # 使用原文件名
            if self.conversion_type == "pdf_to_word":
                output_name = input_path.stem + ".docx"
            else:
                output_name = input_path.stem + ".pdf"
        else:
            # 添加正确的扩展名
            if self.conversion_type == "pdf_to_word":
                if not output_name.endswith(".docx"):
                    output_name += ".docx"
            else:
                if not output_name.endswith(".pdf"):
                    output_name += ".pdf"
        
        output_file = str(output_dir / output_name)
        
        # 检查输出文件是否已存在
        if Path(output_file).exists():
            reply = QMessageBox.question(
                self,
                "文件已存在",
                f"输出文件已存在，是否覆盖？\n{output_file}",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
            )
            if reply == QMessageBox.StandardButton.No:
                return
        
        # 禁用按钮
        self.convert_button.setEnabled(False)
        self.progress_bar.setVisible(True)
        self.progress_bar.setValue(0)
        
        # 开始转换
        self.conversion_thread = ConversionThread(
            self.conversion_type,
            self.input_file,
            output_file
        )
        
        self.conversion_thread.progress_update.connect(self.on_progress_update)
        self.conversion_thread.status_update.connect(self.on_status_update)
        self.conversion_thread.conversion_complete.connect(self.on_conversion_complete)
        
        self.conversion_thread.start()
    
    def on_progress_update(self, value: int):
        """更新进度"""
        self.progress_bar.setValue(value)
    
    def on_status_update(self, message: str):
        """更新状态"""
        self.statusBar().showMessage(message)
        self.progress_label.setText(message)
    
    def on_conversion_complete(self, success: bool, message: str):
        """转换完成处理"""
        self.convert_button.setEnabled(True)
        
        if success:
            self.progress_bar.setValue(100)
            self.progress_label.setText("转换完成！")
            
            QMessageBox.information(
                self,
                "转换成功",
                f"文件已成功转换！\n\n输出文件: {message}"
            )
            
            self.statusBar().showMessage("转换完成")
        else:
            self.progress_bar.setValue(0)
            self.progress_label.setText("转换失败")
            
            QMessageBox.critical(
                self,
                "转换失败",
                f"转换过程中发生错误:\n\n{message}"
            )
        
        self.progress_bar.setVisible(False)
    
    def clear_all(self):
        """清空所有设置"""
        self.input_file = None
        self.output_name_edit.clear()
        self.file_info_label.setText("未选择文件")
        self.convert_button.setEnabled(False)
        self.progress_bar.setValue(0)
        self.progress_bar.setVisible(False)
        self.progress_label.setText("就绪")
        self.statusBar().showMessage("准备就绪，请选择要转换的文件")
    
    def show_about(self):
        """显示关于对话框"""
        QMessageBox.about(
            self,
            "关于 PDF/Word 文件转换工具",
            """<h3>PDF/Word 文件转换工具</h3>
            <p>版本: 1.0.0</p>
            <p>作者: Matrix Agent</p>
            <hr>
            <p><b>功能说明:</b></p>
            <ul>
                <li>PDF 转 Word (.docx)</li>
                <li>Word 转 PDF</li>
                <li>支持拖放文件</li>
                <li>自定义输出文件名</li>
            </ul>
            <hr>
            <p><b>技术栈:</b></p>
            <ul>
                <li>PyQt6 - GUI界面</li>
                <li>PyMuPDF - PDF处理</li>
                <li>python-docx - Word处理</li>
                <li>reportlab - PDF生成</li>
            </ul>
            """
        )


class DropZoneWidget(QLabel):
    """拖放区域组件"""
    
    file_dropped = pyqtSignal(str)
    
    def __init__(self):
        super().__init__()
        self.setProperty("dragOver", "false")
        self.init_ui()
        self.setAcceptDrops(True)
    
    def init_ui(self):
        """初始化界面"""
        self.setText("拖放文件到此处\n\n或点击下方浏览按钮选择文件")
        self.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.setObjectName("dropZone")
        self.setMinimumHeight(120)
        self.setCursor(Qt.CursorShape.PointingHandCursor)
    
    def dragEnterEvent(self, event: QDragEnterEvent):
        """拖拽进入事件"""
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
            self.setProperty("dragOver", "true")
            self.setStyle(self.style())  # 刷新样式
        else:
            event.ignore()
    
    def dragLeaveEvent(self, event):
        """拖拽离开事件"""
        self.setProperty("dragOver", "false")
        self.setStyle(self.style())
    
    def dropEvent(self, event: QDropEvent):
        """放下文件事件"""
        self.setProperty("dragOver", "false")
        self.setStyle(self.style())

        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                if url.isLocalFile():
                    file_path = url.toLocalFile()
                    # 只处理第一个文件
                    self.file_dropped.emit(file_path)
                    event.acceptProposedAction()
                    break
            else:
                # 如果没有找到本地文件，则忽略事件
                event.ignore()
        else:
            event.ignore()


def main():
    """主函数"""
    app = QApplication(sys.argv)
    
    # 设置应用程序信息
    app.setApplicationName("PDF/Word 文件转换工具")
    app.setOrganizationName("Matrix Agent")
    
    # 创建并显示主窗口
    window = FileConverterApp()
    window.show()
    
    # 运行应用程序
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
