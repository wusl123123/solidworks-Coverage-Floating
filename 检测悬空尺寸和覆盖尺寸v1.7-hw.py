# -*- coding: utf-8 -*-
"""
检测图纸悬空尺寸和覆盖尺寸工具
制作人: wsl
制作日期: 2026-06-13
功能说明: 遍历工程图文件，检测悬空尺寸和覆盖尺寸，生成检测报告
"""

import os
import sys
import time
import threading
import pythoncom
from datetime import datetime
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QLineEdit, QPushButton, QListWidget, QListWidgetItem,
    QProgressBar, QTextEdit, QGroupBox, QFileDialog, QScrollArea,
    QSizePolicy, QAbstractItemView
)
from PySide6.QtCore import Qt, QThread, Signal, QTimer
from PySide6.QtGui import QColor, QTextCursor

try:
    import win32com.client
    HAS_WIN32COM = True
except ImportError:
    HAS_WIN32COM = False

# SolidWorks常量
swDocDRAWING = 3


def CBool(val):
    """将COM返回值转换为布尔值"""
    if val is None:
        return False
    if isinstance(val, bool):
        return val
    try:
        return bool(int(val))
    except Exception:
        return bool(val)


class DetectionWorker(QThread):
    """工作线程，用于检测悬空尺寸和覆盖尺寸"""
    progress_update = Signal(int, str)
    log_message = Signal(str)
    file_status_update = Signal(str, str)
    task_complete = Signal(bool, str)
    
    def __init__(self, file_list, output_dir, report_filename, parent=None):
        super().__init__(parent)
        self.file_list = file_list
        self.output_dir = output_dir
        self.report_filename = report_filename
        self.is_running = True
        self.is_paused = False
        self.pause_event = threading.Event()
        self.pause_event.set()
        self.results = {}  # 存储检测结果
    
    def run(self):
        """执行检测任务"""
        try:
            pythoncom.CoInitialize()
            sw_app = win32com.client.Dispatch("SldWorks.Application")
            sw_app.Visible = False
            
            # 禁止弹出对话框
            try:
                sw_app.SetUserPreferenceIntegerValue(270, 1)
            except Exception:
                pass
            
            total_files = len(self.file_list)
            
            for index, file_path in enumerate(self.file_list):
                if not self.is_running:
                    self.log_message.emit("用户取消操作")
                    break
                
                self.pause_event.wait()
                if not self.is_running:
                    self.log_message.emit("用户取消操作")
                    break
                
                try:
                    self.log_message.emit(f"处理文件: {os.path.basename(file_path)}")
                    result = self.detect_dimensions(sw_app, file_path)
                    self.results[file_path] = result
                    
                    # 根据结果更新状态
                    if result['has_dangling'] or result['has_override']:
                        self.file_status_update.emit(file_path, 'warning')
                    else:
                        self.file_status_update.emit(file_path, 'completed')
                    
                    self.log_message.emit(f"完成: {os.path.basename(file_path)} - "
                                        f"悬空:{result['dangling_count']}个, 覆盖:{result['override_count']}个")
                    
                except Exception as e:
                    self.log_message.emit(f"处理失败: {os.path.basename(file_path)} - {str(e)}")
                    self.file_status_update.emit(file_path, 'failed')
                
                progress = int((index + 1) / total_files * 100)
                self.progress_update.emit(progress, f"{index + 1}/{total_files}")
            
            if self.is_running:
                self.generate_report()
                self.log_message.emit("检测完成！")
                self.task_complete.emit(True, "检测完成")
            
            pythoncom.CoUninitialize()
            
        except Exception as e:
            self.log_message.emit(f"致命错误: {str(e)}")
            self.task_complete.emit(False, str(e))
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
    
    def detect_dimensions(self, sw_app, file_path):
        """检测单个文件的悬空尺寸和覆盖尺寸，参照VBA逻辑"""
        result = {
            'dangling': [],
            'override': [],
            'dangling_count': 0,
            'override_count': 0,
            'has_dangling': False,
            'has_override': False
        }
        
        errors = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        warnings = win32com.client.VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
        
        sw_doc = sw_app.OpenDoc6(file_path, swDocDRAWING, 1, "", errors, warnings)
        if sw_doc is None:
            raise Exception("无法打开文档")
        
        need_save = False
        
        try:
            sw_draw = sw_doc
            
            v_sheet_names = sw_draw.GetSheetNames
            
            for sheet_name in v_sheet_names:
                sw_draw.ActivateSheet(sheet_name)
                sw_view = sw_draw.GetFirstView
                
                while sw_view:
                    # ========== 检测悬空尺寸：遍历View的GetFirstAnnotation3 ==========
                    sw_ann = sw_view.GetFirstAnnotation3
                    ann_index = 0
                    while sw_ann:
                        ann_index += 1
                        try:
                            is_dangling = False
                            try:
                                dangling_val = sw_ann.IsDangling
                                if callable(dangling_val):
                                    dangling_val = dangling_val()
                                is_dangling = CBool(dangling_val)
                            except Exception as e:
                                self.log_message.emit(f"    悬空尺寸检测异常(视图:{sw_view.GetName2}, 注释#{ann_index}): {e}")
                            
                            if is_dangling:
                                dim_name = ""
                                try:
                                    dim_name = str(sw_ann.GetName)
                                except Exception:
                                    dim_name = "未知"
                                result['dangling'].append({
                                    'sheet': sheet_name,
                                    'view': str(sw_view.GetName2),
                                    'name': dim_name
                                })
                                result['dangling_count'] += 1
                                result['has_dangling'] = True
                        except Exception as e:
                            self.log_message.emit(f"    悬空尺寸处理异常: {e}")
                        
                        try:
                            sw_ann = sw_ann.GetNext3
                        except Exception:
                            break
                    
                    # ========== 检测覆盖尺寸：遍历View的GetFirstDisplayDimension5 ==========
                    sw_disp_dim = sw_view.GetFirstDisplayDimension5
                    dim_index = 0
                    while sw_disp_dim:
                        dim_index += 1
                        try:
                            is_override = False
                            try:
                                override_val = sw_disp_dim.GetOverride
                                if callable(override_val):
                                    override_val = override_val()
                                is_override = CBool(override_val)
                            except Exception as e1:
                                try:
                                    override_val = sw_disp_dim.GetOverride()
                                    is_override = CBool(override_val)
                                except Exception as e2:
                                    self.log_message.emit(f"    覆盖尺寸检测异常(视图:{sw_view.GetName2}, 尺寸#{dim_index}): {e1} / {e2}")
                            
                            if is_override:
                                sw_ann_od = sw_disp_dim.GetAnnotation
                                dim_name = ""
                                try:
                                    dim_name = str(sw_disp_dim.GetName2())
                                except Exception:
                                    try:
                                        dim_name = str(sw_ann_od.GetName)
                                    except Exception:
                                        dim_name = "未知"
                                result['override'].append({
                                    'sheet': sheet_name,
                                    'view': str(sw_view.GetName2),
                                    'name': dim_name
                                })
                                result['override_count'] += 1
                                result['has_override'] = True
                                
                                # 标红覆盖尺寸（参照VBA: ColorOverridden）
                                cur_layer_override = sw_ann_od.LayerOverride
                                if cur_layer_override % 2 != 1:
                                    sw_ann_od.LayerOverride = cur_layer_override + 1
                                sw_ann_od.Color = 255
                                need_save = True
                        except Exception as e:
                            self.log_message.emit(f"    覆盖尺寸处理异常: {e}")
                        
                        try:
                            sw_disp_dim = sw_disp_dim.GetNext5
                        except Exception:
                            break
                    
                    sw_view = sw_view.GetNextView
            
            # 保存标红后的结果图纸
            if need_save:
                result_filename = os.path.splitext(os.path.basename(file_path))[0] + "_检测结果.slddrw"
                result_path = os.path.join(self.output_dir, result_filename)
                sw_doc.SaveAs3(result_path, 0, 0)
                result['result_path'] = result_path
        finally:
            doc_title = sw_doc.GetTitle
            if callable(doc_title):
                doc_title = doc_title()
            sw_doc = None
            sw_app.CloseDoc(doc_title)
        
        return result
    
    def get_dimension_name(self, sw_disp_dim, sw_ann):
        """获取尺寸名称"""
        try:
            # DisplayDimension.GetName2() 是方法
            name = sw_disp_dim.GetName2()
            if name:
                return str(name)
        except Exception:
            pass
        
        try:
            # 尝试从Annotation获取名称
            name = sw_ann.GetName
            if name:
                return str(name)
        except Exception:
            pass
        
        return "未知尺寸"
    
    def generate_report(self):
        """生成检测报告"""
        if not self.results:
            return
        
        if self.report_filename and self.report_filename.strip():
            filename = self.report_filename.strip()
            if not filename.endswith('.txt'):
                filename += '.txt'
        else:
            filename = f"检测报告_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        
        report_path = os.path.join(self.output_dir, filename)
        
        dangling_files = []
        override_files = []
        total_dangling = 0
        total_override = 0
        
        for file_path, result in self.results.items():
            total_dangling += result['dangling_count']
            total_override += result['override_count']
            if result['has_dangling']:
                dangling_files.append(os.path.basename(file_path))
            if result['has_override']:
                override_files.append(os.path.basename(file_path))
        
        with open(report_path, 'w', encoding='utf-8') as f:
            f.write("=" * 60 + "\n")
            f.write("工程图悬空尺寸和覆盖尺寸检测报告\n")
            f.write(f"检测时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write("=" * 60 + "\n\n")
            
            f.write("【汇总】\n")
            f.write(f"  总文件数: {len(self.results)}\n")
            f.write(f"  含悬空尺寸文件数: {len(dangling_files)}\n")
            f.write(f"  含覆盖尺寸文件数: {len(override_files)}\n")
            f.write(f"  悬空尺寸总数: {total_dangling}\n")
            f.write(f"  覆盖尺寸总数: {total_override}\n\n")
            
            if dangling_files:
                f.write("【以下图纸存在悬空尺寸】\n")
                for fn in dangling_files:
                    f.write(f"  - {fn}\n")
                f.write("\n")
            
            if override_files:
                f.write("【以下图纸存在覆盖尺寸】\n")
                for fn in override_files:
                    f.write(f"  - {fn}\n")
                f.write("\n")
            
            f.write("=" * 60 + "\n")
            f.write("【详细检测结果】\n")
            f.write("=" * 60 + "\n\n")
            
            for file_path, result in self.results.items():
                f.write(f"文件: {os.path.basename(file_path)}\n")
                f.write("-" * 40 + "\n")
                
                if result['has_dangling']:
                    f.write(f"  悬空尺寸 ({result['dangling_count']}个):\n")
                    for item in result['dangling']:
                        f.write(f"    - 图纸:{item['sheet']}, 视图:{item['view']}, 尺寸:{item['name']}\n")
                else:
                    f.write("  悬空尺寸: 无\n")
                
                if result['has_override']:
                    f.write(f"  覆盖尺寸 ({result['override_count']}个):\n")
                    for item in result['override']:
                        f.write(f"    - 图纸:{item['sheet']}, 视图:{item['view']}, 尺寸:{item['name']}\n")
                else:
                    f.write("  覆盖尺寸: 无\n")
                
                if result.get('result_path'):
                    f.write(f"  结果图纸: {result['result_path']}\n")
                
                f.write("\n")
            
            f.write("=" * 60 + "\n")
            f.write("检测完成\n")
            f.write("=" * 60 + "\n")
        
        self.log_message.emit(f"报告已生成: {report_path}")
    
    def pause(self):
        """暂停任务"""
        self.is_paused = True
        self.pause_event.clear()
    
    def resume(self):
        """继续任务"""
        self.is_paused = False
        self.pause_event.set()
    
    def stop(self):
        """停止任务"""
        self.is_running = False
        self.pause_event.set()


class LogAreaWidget(QWidget):
    """日志区域组件"""
    
    def __init__(self, parent=None):
        super().__init__(parent)
        self.start_time = 0
        self.timer = None
        self.init_ui()
    
    def init_ui(self):
        """初始化UI"""
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(8)
        
        # 日志文本区域
        self.log_text = QTextEdit()
        self.log_text.setReadOnly(True)
        self.log_text.setMaximumHeight(400)
        layout.addWidget(self.log_text)
        
        # 进度条和计时器区域
        progress_layout = QHBoxLayout()
        
        self.progress_bar = QProgressBar()
        self.progress_bar.setStyleSheet("QProgressBar { height: 20px; }")
        self.progress_bar.setValue(0)
        progress_layout.addWidget(self.progress_bar)
        
        self.timer_label = QLabel("时间: 00:00:00")
        self.timer_label.setStyleSheet("font-weight: bold;")
        progress_layout.addWidget(self.timer_label)
        
        progress_layout.addStretch()
        layout.addLayout(progress_layout)
        
        # 按钮区域
        btn_layout = QHBoxLayout()
        self.btn_save_log = QPushButton("保存日志")
        self.btn_save_log.clicked.connect(self.save_log)
        btn_layout.addWidget(self.btn_save_log)
        
        self.btn_clear_log = QPushButton("清空日志")
        self.btn_clear_log.clicked.connect(self.clear_log)
        btn_layout.addWidget(self.btn_clear_log)
        
        btn_layout.addStretch()
        layout.addLayout(btn_layout)
    
    def add_log(self, message):
        """添加日志消息"""
        timestamp = time.strftime("%H:%M:%S", time.localtime())
        self.log_text.append(f"[{timestamp}] {message}")
        self.log_text.verticalScrollBar().setValue(self.log_text.verticalScrollBar().maximum())
    
    def set_progress(self, value):
        """设置进度条"""
        if 0 <= value <= 100:
            self.progress_bar.setValue(value)
    
    def start_timer(self):
        """启动计时器"""
        self.start_time = time.time()
        self.timer_label.setText("时间: 00:00:00")
        
        from PySide6.QtCore import QTimer
        self.timer = QTimer()
        self.timer.timeout.connect(self.update_timer)
        self.timer.start(1000)
    
    def stop_timer(self):
        """停止计时器"""
        if self.timer:
            self.timer.stop()
            self.timer = None
    
    def update_timer(self):
        """更新计时器"""
        elapsed = int(time.time() - self.start_time)
        hours = elapsed // 3600
        minutes = (elapsed % 3600) // 60
        seconds = elapsed % 60
        self.timer_label.setText(f"时间: {hours:02d}:{minutes:02d}:{seconds:02d}")
    
    def save_log(self):
        """保存日志"""
        if not self.log_text.toPlainText():
            self.add_log("日志为空，无需保存")
            return
        
        file_path, _ = QFileDialog.getSaveFileName(self, "保存日志", "log.txt", "Text Files (*.txt)")
        
        if file_path:
            try:
                with open(file_path, 'w', encoding='utf-8') as f:
                    f.write(self.log_text.toPlainText())
                self.add_log(f"日志已保存到: {file_path}")
            except Exception as e:
                self.add_log(f"保存失败: {str(e)}")
    
    def clear_log(self):
        """清空日志"""
        self.log_text.clear()
        self.add_log("日志已清空")


class MainWindow(QMainWindow):
    """主窗口"""
    
    def __init__(self):
        super().__init__()
        self.worker = None
        self.source_files = []  # 源文件列表
        self.init_ui()
    
    def init_ui(self):
        """初始化UI"""
        self.setWindowTitle("检测图纸悬空尺寸和覆盖尺寸工具")
        self.setGeometry(100, 100, 1000, 800)
        
        # 创建中央部件
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        
        # 主布局
        main_layout = QVBoxLayout(central_widget)
        main_layout.setSpacing(10)
        main_layout.setContentsMargins(10, 10, 10, 10)
        
        # 区域1: 源文件夹选择
        group1 = self.create_source_group()
        main_layout.addWidget(group1)
        
        # 区域2: 结果保存文件夹选择
        group2 = self.create_output_group()
        main_layout.addWidget(group2)
        
        # 区域3: 日志区域
        group3 = self.create_log_group()
        main_layout.addWidget(group3)
        
        # 区域4: 控制按钮
        group4 = self.create_control_group()
        main_layout.addWidget(group4)
    
    def create_source_group(self):
        """创建源文件夹选择区域"""
        group = QGroupBox("源文件夹选择")
        layout = QVBoxLayout(group)
        
        # 文件夹路径选择
        path_layout = QHBoxLayout()
        self.source_path_edit = QLineEdit()
        self.source_path_edit.setPlaceholderText("选择包含工程图文件的文件夹...")
        path_layout.addWidget(self.source_path_edit)
        
        btn_select_source = QPushButton("选择文件夹")
        btn_select_source.clicked.connect(self.select_source_folder)
        path_layout.addWidget(btn_select_source)
        
        layout.addLayout(path_layout)
        
        # 搜索区域
        search_layout = QHBoxLayout()
        self.search_edit = QLineEdit()
        self.search_edit.setPlaceholderText("输入文件名关键词搜索...")
        self.search_edit.textChanged.connect(self.search_files)
        search_layout.addWidget(self.search_edit)
        
        btn_search = QPushButton("搜索")
        btn_search.clicked.connect(self.search_files)
        search_layout.addWidget(btn_search)
        
        btn_clear_search = QPushButton("清除搜索")
        btn_clear_search.clicked.connect(self.clear_search)
        search_layout.addWidget(btn_clear_search)
        
        layout.addLayout(search_layout)
        
        # 文件列表
        self.file_list_widget = QListWidget()
        self.file_list_widget.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.file_list_widget.setMaximumHeight(300)
        layout.addWidget(self.file_list_widget)
        
        # 按钮区域
        btn_layout = QHBoxLayout()
        btn_refresh = QPushButton("刷新")
        btn_refresh.clicked.connect(self.refresh_file_list)
        btn_layout.addWidget(btn_refresh)
        
        btn_delete_selected = QPushButton("删除选中")
        btn_delete_selected.clicked.connect(self.delete_selected_files)
        btn_layout.addWidget(btn_delete_selected)
        
        btn_delete_unselected = QPushButton("删除未选择")
        btn_delete_unselected.clicked.connect(self.delete_unselected_files)
        btn_layout.addWidget(btn_delete_unselected)
        
        btn_delete_all = QPushButton("删除全部")
        btn_delete_all.clicked.connect(self.delete_all_files)
        btn_layout.addWidget(btn_delete_all)
        
        btn_layout.addStretch()
        layout.addLayout(btn_layout)
        
        return group
    
    def create_output_group(self):
        """创建结果保存文件夹选择区域"""
        group = QGroupBox("结果保存文件夹")
        layout = QVBoxLayout(group)
        
        # 文件夹选择行
        folder_layout = QHBoxLayout()
        self.output_path_edit = QLineEdit()
        self.output_path_edit.setPlaceholderText("选择输出文件夹...")
        folder_layout.addWidget(self.output_path_edit)
        
        btn_select_output = QPushButton("选择文件夹")
        btn_select_output.clicked.connect(self.select_output_folder)
        folder_layout.addWidget(btn_select_output)
        
        layout.addLayout(folder_layout)
        
        # 报告文件名显示行（只读）
        filename_layout = QHBoxLayout()
        filename_label = QLabel("报告文件名:")
        filename_layout.addWidget(filename_label)
        
        self.report_filename_edit = QLineEdit()
        self.report_filename_edit.setPlaceholderText("检测报告_日期_时间")
        self.report_filename_edit.setReadOnly(True)  # 设置为只读，不允许用户修改
        filename_layout.addWidget(self.report_filename_edit)
        
        filename_ext_label = QLabel(".txt")
        filename_layout.addWidget(filename_ext_label)
        
        # 添加刷新报告文件名按钮
        self.btn_new_report = QPushButton("新报告文件")
        self.btn_new_report.clicked.connect(self.refresh_report_filename)
        filename_layout.addWidget(self.btn_new_report)
        
        # 添加打开文件夹按钮
        self.btn_open_report_folder = QPushButton("打开报告文件夹")
        self.btn_open_report_folder.clicked.connect(self.open_report_folder)
        self.btn_open_report_folder.setEnabled(False)  # 初始状态禁用
        filename_layout.addWidget(self.btn_open_report_folder)
        
        filename_layout.addStretch()
        layout.addLayout(filename_layout)
        
        # 设置默认报告文件名
        self.report_filename_edit.setText(f"检测报告_{datetime.now().strftime('%Y%m%d_%H%M%S')}")
        
        return group
    
    def create_log_group(self):
        """创建日志区域"""
        group = QGroupBox("日志")
        layout = QVBoxLayout(group)
        
        self.log_widget = LogAreaWidget()
        layout.addWidget(self.log_widget)
        
        return group
    
    def create_control_group(self):
        """创建控制按钮区域"""
        group = QGroupBox("控制")
        layout = QHBoxLayout(group)
        
        self.btn_start = QPushButton("开始")
        self.btn_start.clicked.connect(self.start_detection)
        layout.addWidget(self.btn_start)
        
        self.btn_pause = QPushButton("暂停")
        self.btn_pause.clicked.connect(self.pause_detection)
        self.btn_pause.setEnabled(False)
        layout.addWidget(self.btn_pause)
        
        self.btn_resume = QPushButton("继续")
        self.btn_resume.clicked.connect(self.resume_detection)
        self.btn_resume.setEnabled(False)
        layout.addWidget(self.btn_resume)
        
        self.btn_stop = QPushButton("结束")
        self.btn_stop.clicked.connect(self.stop_detection)
        self.btn_stop.setEnabled(False)
        layout.addWidget(self.btn_stop)
        
        layout.addStretch()
        
        return group
    
    def select_source_folder(self):
        """选择源文件夹，自动遍历加载所有.slddrw文件"""
        folder = QFileDialog.getExistingDirectory(self, "选择文件夹")
        if folder:
            self.source_path_edit.setText(folder)
            self.load_drawing_files(folder)
    
    def load_drawing_files(self, folder):
        """加载文件夹中的工程图文件"""
        self.file_list_widget.clear()
        self.source_files = []
        
        try:
            for file in os.listdir(folder):
                if file.lower().endswith('.slddrw'):
                    file_path = os.path.join(folder, file)
                    self.source_files.append(file_path)
                    self.file_list_widget.addItem(file)
            
            self.log_widget.add_log(f"已加载 {len(self.source_files)} 个工程图文件")
        except Exception as e:
            self.log_widget.add_log(f"加载文件失败: {str(e)}")
    
    def refresh_file_list(self):
        """刷新文件列表"""
        folder = self.source_path_edit.text()
        if folder and os.path.isdir(folder):
            self.load_drawing_files(folder)
        else:
            self.log_widget.add_log("请先选择有效的文件夹")
    
    def delete_selected_files(self):
        """删除选中的文件"""
        selected_items = self.file_list_widget.selectedItems()
        if not selected_items:
            self.log_widget.add_log("请先选择要删除的文件")
            return
        
        # 获取选中文件路径
        selected_paths = set(item.text() for item in selected_items)
        
        # 从列表和源文件中移除
        for item in selected_items:
            row = self.file_list_widget.row(item)
            self.file_list_widget.takeItem(row)
        
        self.source_files = [f for f in self.source_files if os.path.basename(f) not in selected_paths]
        self.log_widget.add_log(f"已删除 {len(selected_paths)} 个文件")
    
    def delete_all_files(self):
        """删除全部文件"""
        self.file_list_widget.clear()
        self.source_files = []
        self.log_widget.add_log("已清空文件列表")
    
    def delete_unselected_files(self):
        """删除未选择的文件"""
        selected_items = self.file_list_widget.selectedItems()
        
        if not selected_items:
            self.log_widget.add_log("请先选择要保留的文件")
            return
        
        # 获取选中文件路径
        selected_paths = set()
        for item in selected_items:
            file_path = os.path.join(self.source_path_edit.text(), item.text())
            selected_paths.add(file_path)
        
        # 从源文件列表中筛选出选中的文件
        self.source_files = [f for f in self.source_files if f in selected_paths]
        
        # 重新加载文件列表
        self.file_list_widget.clear()
        for file_path in self.source_files:
            self.file_list_widget.addItem(os.path.basename(file_path))
        
        self.log_widget.add_log(f"已删除未选择的文件，保留 {len(self.source_files)} 个文件")
    
    def search_files(self):
        """搜索文件（支持模糊搜索，与Windows文件管理器逻辑一致）"""
        search_text = self.search_edit.text().strip().lower()
        
        if not self.source_files:
            self.log_widget.add_log("请先加载文件列表")
            return
        
        # 清空列表
        self.file_list_widget.clear()
        
        if not search_text:
            # 搜索框为空时显示全部文件
            for file_path in self.source_files:
                self.file_list_widget.addItem(os.path.basename(file_path))
            self.log_widget.add_log(f"显示全部 {len(self.source_files)} 个文件")
            return
        
        # 模糊搜索：支持部分匹配、不区分大小写
        matched_count = 0
        for file_path in self.source_files:
            file_name = os.path.basename(file_path).lower()
            # 支持多个关键词搜索（空格分隔）
            keywords = search_text.split()
            if all(keyword in file_name for keyword in keywords):
                self.file_list_widget.addItem(os.path.basename(file_path))
                matched_count += 1
        
        self.log_widget.add_log(f"搜索到 {matched_count} 个匹配文件")
    
    def clear_search(self):
        """清除搜索，显示全部文件"""
        self.search_edit.clear()
        self.file_list_widget.clear()
        
        for file_path in self.source_files:
            self.file_list_widget.addItem(os.path.basename(file_path))
        
        self.log_widget.add_log(f"已清除搜索，显示全部 {len(self.source_files)} 个文件")
    
    def select_output_folder(self):
        """选择输出文件夹"""
        folder = QFileDialog.getExistingDirectory(self, "选择文件夹")
        if folder:
            self.output_path_edit.setText(folder)
            # 选择输出文件夹后启用打开报告文件夹按钮
            self.btn_open_report_folder.setEnabled(True)
    
    def open_report_folder(self):
        """打开报告文件所在的文件夹"""
        output_folder = self.output_path_edit.text()
        if output_folder and os.path.isdir(output_folder):
            # 使用Windows资源管理器打开文件夹
            os.startfile(output_folder)
            self.log_widget.add_log(f"已打开报告文件夹: {output_folder}")
        else:
            self.log_widget.add_log("报告文件夹无效")
    
    def refresh_report_filename(self):
        """刷新报告文件名（按当前时间生成新文件名）"""
        new_filename = f"检测报告_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
        self.report_filename_edit.setText(new_filename)
        self.log_widget.add_log(f"已刷新报告文件名: {new_filename}")
    
    def start_detection(self):
        """开始检测"""
        if not self.source_files:
            self.log_widget.add_log("请先加载工程图文件")
            return
        
        output_folder = self.output_path_edit.text()
        if not output_folder:
            self.log_widget.add_log("请选择结果保存文件夹")
            return
        
        if not os.path.isdir(output_folder):
            self.log_widget.add_log("结果保存文件夹无效")
            return
        
        if not HAS_WIN32COM:
            self.log_widget.add_log("错误: 未安装pywin32库")
            return
        
        # 获取当前文件列表中显示的文件路径
        displayed_names = set()
        for i in range(self.file_list_widget.count()):
            displayed_names.add(self.file_list_widget.item(i).text())
        
        file_list = [f for f in self.source_files if os.path.basename(f) in displayed_names]
        
        if not file_list:
            self.log_widget.add_log("没有可处理的文件")
            return
        
        # 重置UI状态
        self.log_widget.clear_log()
        self.log_widget.add_log("开始检测...")
        self.log_widget.start_timer()
        
        # 更新按钮状态
        self.btn_start.setEnabled(False)
        self.btn_pause.setEnabled(True)
        self.btn_stop.setEnabled(True)
        
        # 启动工作线程
        report_filename = self.report_filename_edit.text()
        self.worker = DetectionWorker(file_list, output_folder, report_filename)
        self.worker.log_message.connect(self.log_widget.add_log)
        self.worker.progress_update.connect(self.log_widget.set_progress)
        self.worker.file_status_update.connect(self.update_file_status)
        self.worker.task_complete.connect(self.on_task_complete)
        self.worker.start()
    
    def pause_detection(self):
        """暂停检测"""
        if self.worker:
            self.worker.pause()
            self.btn_pause.setEnabled(False)
            self.btn_resume.setEnabled(True)
            self.log_widget.add_log("已暂停")
    
    def resume_detection(self):
        """继续检测"""
        if self.worker:
            self.worker.resume()
            self.btn_pause.setEnabled(True)
            self.btn_resume.setEnabled(False)
            self.log_widget.add_log("继续执行")
    
    def stop_detection(self):
        """停止检测"""
        if self.worker:
            self.worker.stop()
            self.btn_start.setEnabled(True)
            self.btn_pause.setEnabled(False)
            self.btn_resume.setEnabled(False)
            self.btn_stop.setEnabled(False)
            self.log_widget.add_log("已停止")
    
    def update_file_status(self, file_path, status):
        """更新文件状态"""
        file_name = os.path.basename(file_path)
        
        for i in range(self.file_list_widget.count()):
            item = self.file_list_widget.item(i)
            if item.text() == file_name:
                if status == 'completed':
                    item.setBackground(QColor(144, 238, 144))  # 浅绿色
                elif status == 'warning':
                    item.setBackground(QColor(255, 255, 0))  # 黄色
                elif status == 'failed':
                    item.setBackground(QColor(255, 99, 71))  # 浅红色
                break
    
    def on_task_complete(self, success, message):
        """任务完成回调"""
        self.log_widget.stop_timer()
        self.btn_start.setEnabled(True)
        self.btn_pause.setEnabled(False)
        self.btn_resume.setEnabled(False)
        self.btn_stop.setEnabled(False)
        self.log_widget.add_log(message)


if __name__ == "__main__":
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())
