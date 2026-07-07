import os
from PyQt6.QtWidgets import (
    QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QGridLayout,
    QPushButton, QLabel, QLineEdit, QFileDialog, QTableWidget,
    QTableWidgetItem, QProgressBar, QHeaderView, QAbstractItemView,
    QMessageBox, QFrame
)
from PyQt6.QtCore import Qt, QThread, pyqtSignal
from PyQt6.QtGui import QDragEnterEvent, QDropEvent

from gui.worker import ConversionWorker

class DragDropArea(QFrame):
    """
    Custom widget designed to capture drag-and-drop operations
    for Excel files and directories containing Excel files.
    """
    files_dropped = pyqtSignal(list)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setAcceptDrops(True)
        self.setFrameStyle(QFrame.Shape.StyledPanel | QFrame.Shadow.Sunken)
        self.setLineWidth(2)
        self.setMinimumHeight(130)
        
        # Style with a dashed border representing a drop zone
        self.setStyleSheet("""
            QFrame {
                border: 2px dashed #3498db;
                border-radius: 8px;
                background-color: #f7f9fa;
            }
            QFrame:hover {
                background-color: #ebf5fb;
                border-color: #2980b9;
            }
        """)

        layout = QVBoxLayout(self)
        self.label = QLabel("여기에 엑셀 파일 (.xlsx, .xls) 또는 폴더를 끌어다 놓으세요", self)
        self.label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.label.setStyleSheet("color: #2c3e50; font-size: 13px; font-weight: bold;")
        layout.addWidget(self.label)

    def dragEnterEvent(self, event: QDragEnterEvent):
        # Allow dragging if files or folders are included
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            event.ignore()

    def dropEvent(self, event: QDropEvent):
        file_paths = []
        for url in event.mimeData().urls():
            local_path = url.toLocalFile()
            if os.path.isdir(local_path):
                # Recursively discover Excel files inside folders
                for root, _, files in os.walk(local_path):
                    for file in files:
                        if file.lower().endswith(('.xlsx', '.xls')):
                            file_paths.append(os.path.abspath(os.path.join(root, file)))
            elif os.path.isfile(local_path):
                if local_path.lower().endswith(('.xlsx', '.xls')):
                    file_paths.append(os.path.abspath(local_path))
        
        if file_paths:
            self.files_dropped.emit(file_paths)
            event.acceptProposedAction()
        else:
            event.ignore()


class MainWindow(QMainWindow):
    """
    Main Application Window for Excel-to-PDF Converter.
    Handles the UI layout, folder selections, file list population,
    and coordinates background execution via QThread and ConversionWorker.
    """
    def __init__(self):
        super().__init__()
        self.setWindowTitle("엑셀 파일 PDF 일괄 변환기")
        self.setMinimumSize(800, 600)
        
        self.file_list = []  # Store absolute paths of distinct files to convert
        self.output_directory = ""
        self.worker = None
        self.thread = None

        self.init_ui()

    def init_ui(self):
        # Central layout container
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)
        main_layout.setContentsMargins(20, 20, 20, 20)
        main_layout.setSpacing(15)

        # 1. Folder Directory Selection Grid Layout
        folder_layout = QGridLayout()
        folder_layout.setSpacing(10)

        # Input Directory (Optional, for batch imports)
        folder_layout.addWidget(QLabel("입력 폴더 (선택):"), 0, 0)
        self.input_dir_edit = QLineEdit()
        self.input_dir_edit.setReadOnly(True)
        self.input_dir_edit.setPlaceholderText("엑셀 파일이 위치한 폴더를 선택하세요...")
        folder_layout.addWidget(self.input_dir_edit, 0, 1)
        self.btn_browse_input = QPushButton("찾아보기...")
        self.btn_browse_input.clicked.connect(self.browse_input_folder)
        folder_layout.addWidget(self.btn_browse_input, 0, 2)

        # Output Directory (Required)
        folder_layout.addWidget(QLabel("출력 폴더 (필수):"), 1, 0)
        self.output_dir_edit = QLineEdit()
        self.output_dir_edit.setReadOnly(True)
        self.output_dir_edit.setPlaceholderText("변환된 PDF를 저장할 출력 폴더를 선택하세요...")
        folder_layout.addWidget(self.output_dir_edit, 1, 1)
        self.btn_browse_output = QPushButton("찾아보기...")
        self.btn_browse_output.clicked.connect(self.browse_output_folder)
        folder_layout.addWidget(self.btn_browse_output, 1, 2)

        main_layout.addLayout(folder_layout)

        # 2. Drag & Drop Area
        self.drag_drop_area = DragDropArea()
        self.drag_drop_area.files_dropped.connect(self.add_files)
        main_layout.addWidget(self.drag_drop_area)

        # 3. List Header controls
        list_header_layout = QHBoxLayout()
        list_header_layout.addWidget(QLabel("변환 대상 파일 목록:"))
        list_header_layout.addStretch()

        self.btn_add_files = QPushButton("파일 개별 추가...")
        self.btn_add_files.clicked.connect(self.add_files_manually)
        list_header_layout.addWidget(self.btn_add_files)

        self.btn_clear_list = QPushButton("목록 비우기")
        self.btn_clear_list.clicked.connect(self.clear_file_list)
        list_header_layout.addWidget(self.btn_clear_list)

        main_layout.addLayout(list_header_layout)

        # 4. File Status Table (Table Widget)
        self.table_widget = QTableWidget(0, 4)
        self.table_widget.setHorizontalHeaderLabels(["파일명", "크기 (KB)", "변환 상태", "상세 정보"])
        self.table_widget.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Interactive)
        self.table_widget.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        self.table_widget.horizontalHeader().setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        self.table_widget.horizontalHeader().setSectionResizeMode(3, QHeaderView.ResizeMode.Stretch)
        self.table_widget.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table_widget.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table_widget.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        main_layout.addWidget(self.table_widget)

        # 5. Progress Section
        progress_layout = QVBoxLayout()
        progress_layout.setSpacing(5)
        self.status_label = QLabel("준비 완료")
        self.status_label.setStyleSheet("color: #7f8c8d; font-weight: bold;")
        progress_layout.addWidget(self.status_label)

        self.progress_bar = QProgressBar()
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        progress_layout.addWidget(self.progress_bar)

        main_layout.addLayout(progress_layout)

        # 6. Action Execution Button
        action_layout = QHBoxLayout()
        action_layout.addStretch()
        self.btn_convert = QPushButton("변환 시작")
        self.btn_convert.setStyleSheet("""
            QPushButton {
                font-weight: bold;
                padding: 8px 30px;
                background-color: #2ecc71;
                color: white;
                border: none;
                border-radius: 4px;
                font-size: 14px;
            }
            QPushButton:hover {
                background-color: #27ae60;
            }
            QPushButton:disabled {
                background-color: #bdc3c7;
            }
        """)
        self.btn_convert.clicked.connect(self.start_conversion)
        action_layout.addWidget(self.btn_convert)
        main_layout.addLayout(action_layout)

    def browse_input_folder(self):
        dir_path = QFileDialog.getExistingDirectory(self, "입력 폴더 선택")
        if dir_path:
            self.input_dir_edit.setText(dir_path)
            
            # Auto-scan the input directory for Excel files
            excel_files = []
            for root, _, files in os.walk(dir_path):
                for file in files:
                    if file.lower().endswith(('.xlsx', '.xls')):
                        excel_files.append(os.path.abspath(os.path.join(root, file)))
            
            if excel_files:
                self.add_files(excel_files)

    def browse_output_folder(self):
        dir_path = QFileDialog.getExistingDirectory(self, "출력 폴더 선택")
        if dir_path:
            self.output_directory = dir_path
            self.output_dir_edit.setText(dir_path)

    def add_files_manually(self):
        files, _ = QFileDialog.getOpenFileNames(
            self, "엑셀 파일 선택", "", "엑셀 파일 (*.xlsx *.xls)"
        )
        if files:
            self.add_files(files)

    def add_files(self, file_paths: list[str]):
        """
        Populates the files list and the table widget, avoiding duplicates.
        """
        for path in file_paths:
            abs_path = os.path.abspath(path)
            if abs_path not in self.file_list:
                self.file_list.append(abs_path)
                
                row = self.table_widget.rowCount()
                self.table_widget.insertRow(row)
                
                # Column 0: File Name
                self.table_widget.setItem(row, 0, QTableWidgetItem(os.path.basename(abs_path)))
                # Column 1: Size (KB)
                try:
                    size_kb = int(os.path.getsize(abs_path) / 1024)
                    size_str = f"{size_kb:,}"
                except OSError:
                    size_str = "알 수 없음"
                self.table_widget.setItem(row, 1, QTableWidgetItem(size_str))
                
                # Column 2: Conversion Status
                status_item = QTableWidgetItem("대기 중")
                status_item.setForeground(Qt.GlobalColor.darkYellow)
                self.table_widget.setItem(row, 2, status_item)
                
                # Column 3: Full Absolute Path
                self.table_widget.setItem(row, 3, QTableWidgetItem(abs_path))

        # Dynamically set output directory if it is empty
        if not self.output_directory and self.file_list:
            default_out = os.path.dirname(self.file_list[0])
            self.output_directory = default_out
            self.output_dir_edit.setText(default_out)

    def clear_file_list(self):
        self.file_list.clear()
        self.table_widget.setRowCount(0)
        self.progress_bar.setValue(0)
        self.status_label.setText("준비 완료")

    def toggle_ui(self, enabled: bool):
        """
        Locks/unlocks interactive components to guarantee state isolation.
        """
        self.btn_browse_input.setEnabled(enabled)
        self.btn_browse_output.setEnabled(enabled)
        self.btn_add_files.setEnabled(enabled)
        self.btn_clear_list.setEnabled(enabled)
        self.btn_convert.setEnabled(enabled)
        self.drag_drop_area.setEnabled(enabled)

    def start_conversion(self):
        """
        Spawns the background execution environment and starts conversion.
        """
        if not self.file_list:
            QMessageBox.warning(self, "경고", "변환할 엑셀 파일이 지정되지 않았습니다.")
            return
        if not self.output_directory:
            QMessageBox.warning(self, "경고", "변환 결과를 저장할 출력 폴더를 선택하십시오.")
            return

        # 1. Prepare UI
        self.toggle_ui(False)
        self.progress_bar.setValue(0)
        
        # Reset row states
        for row in range(self.table_widget.rowCount()):
            status_item = self.table_widget.item(row, 2)
            status_item.setText("대기 중")
            status_item.setForeground(Qt.GlobalColor.darkYellow)
            self.table_widget.setItem(row, 3, QTableWidgetItem(self.file_list[row]))

        # 2. Configure thread-safe worker and run environment
        self.thread = QThread()
        self.worker = ConversionWorker(self.file_list, self.output_directory)
        self.worker.moveToThread(self.thread)

        # Connect Worker signals to GUI update slots
        self.thread.started.connect(self.worker.run_conversions)
        self.worker.file_started.connect(self.on_file_started)
        self.worker.file_finished.connect(self.on_file_finished)
        self.worker.progress_changed.connect(self.on_progress_changed)
        self.worker.finished.connect(self.on_finished)
        
        # Cleanup hooks on completion
        self.worker.finished.connect(self.thread.quit)
        self.worker.finished.connect(self.worker.deleteLater)
        self.thread.finished.connect(self.thread.deleteLater)

        # 3. Boot thread
        self.thread.start()

    # Worker Thread Callback Slots
    def on_file_started(self, file_name: str):
        self.status_label.setText(f"변환 중: {file_name} ...")
        # Update row state in the table
        for row in range(self.table_widget.rowCount()):
            if self.table_widget.item(row, 0).text() == file_name:
                status_item = self.table_widget.item(row, 2)
                status_item.setText("변환 중...")
                status_item.setForeground(Qt.GlobalColor.blue)
                break

    def on_file_finished(self, file_name: str, success: bool, message: str):
        for row in range(self.table_widget.rowCount()):
            if self.table_widget.item(row, 0).text() == file_name:
                status_item = self.table_widget.item(row, 2)
                if success:
                    status_item.setText("성공")
                    status_item.setForeground(Qt.GlobalColor.darkGreen)
                else:
                    status_item.setText("실패")
                    status_item.setForeground(Qt.GlobalColor.red)
                
                # Show reason or confirmation in Details column
                self.table_widget.setItem(row, 3, QTableWidgetItem(message))
                break

    def on_progress_changed(self, percent: int):
        self.progress_bar.setValue(percent)

    def on_finished(self, all_success: bool):
        self.toggle_ui(True)
        if all_success:
            self.status_label.setText("변환 완료 (모든 작업 성공)")
            QMessageBox.information(self, "완료", "모든 엑셀 파일이 성공적으로 PDF로 변환되었습니다.")
        else:
            self.status_label.setText("일부 파일 변환 실패")
            QMessageBox.warning(self, "경고", "변환 작업은 종료되었으나, 일부 파일 변환에 실패하였습니다. 상세 내역을 참고하십시오.")
