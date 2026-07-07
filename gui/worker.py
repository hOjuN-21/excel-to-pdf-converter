from PyQt6.QtCore import QObject, pyqtSignal
import os
import sys
from converter import ExcelToPDFConverter

class ConversionWorker(QObject):
    # Signals required by the interface contract
    file_started = pyqtSignal(str)              # Emits input file name currently being converted
    file_finished = pyqtSignal(str, bool, str)  # Emits (file_name, success, message)
    progress_changed = pyqtSignal(int)          # Emits overall completion percentage (0-100)
    finished = pyqtSignal(bool)                 # Emits success status of the entire batch

    def __init__(self, input_paths: list[str], output_dir: str):
        super().__init__()
        self.input_paths = input_paths
        self.output_dir = output_dir

    def run_conversions(self):
        """
        Executes the conversion batch on the files.
        Runs on the worker thread, calling the converter engine.
        """
        try:
            converter = ExcelToPDFConverter()
            total_files = len(self.input_paths)
            if total_files == 0:
                self.progress_changed.emit(100)
                self.finished.emit(True)
                return

            all_success = True
            for idx, file_path in enumerate(self.input_paths):
                file_name = os.path.basename(file_path)
                self.file_started.emit(file_name)

                # Execute conversion using converter core
                try:
                    success, message = converter.convert_file(file_path, self.output_dir)
                except Exception as ex:
                    success = False
                    message = f"Error during conversion: {str(ex)}"

                if not success:
                    all_success = False

                self.file_finished.emit(file_name, success, message)

                # Compute overall percentage progress
                percent = int(((idx + 1) / total_files) * 100)
                self.progress_changed.emit(percent)

            self.finished.emit(all_success)
        except Exception as e:
            # Fallback error reporting for unexpected exceptions in worker loop
            print(f"Exception in ConversionWorker: {e}", file=sys.stderr)
            self.file_finished.emit("GlobalError", False, f"Worker loop exception: {str(e)}")
            self.finished.emit(False)
