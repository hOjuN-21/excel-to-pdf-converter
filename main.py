import sys
from PyQt6.QtWidgets import QApplication
from gui.main_window import MainWindow

def main():
    # Initialize the QApplication instance
    app = QApplication(sys.argv)
    
    # Instantiate and configure the main application window
    window = MainWindow()
    window.show()
    
    # Start the event loop
    sys.exit(app.exec())

if __name__ == "__main__":
    main()
