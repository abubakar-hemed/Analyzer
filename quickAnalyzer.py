import sys
from PyQt6.QtWidgets import QApplication, QMainWindow, QWidget, QTabWidget, QFormLayout, QGridLayout, QLineEdit, \
    QDateEdit, QPushButton, QTextEdit, QToolBar, QStatusBar, QTableWidget, QComboBox, QListWidget
from PyQt6.QtGui import QIcon, QAction
import os
import FacilityNames

global fname
global datalist
datalist = []
#def qAn():
class MainWindow(QMainWindow):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)

        self.setWindowTitle('[Quick Analyzer][Analysis]')
        self.setWindowIcon(QIcon('Analysis.ico'))
        self.setGeometry(100, 100, 800, 500)

        #create main layout
        main_grid = QWidget()
        self.setCentralWidget(main_grid)
        main_layout = QGridLayout()
        main_grid.setLayout(main_layout)

        #create TabWidget
        tab = QTabWidget(main_grid)

        #Tab 1 write your query and run
        run_own_query = QWidget()
        layout = QGridLayout()
        run_own_query.setLayout(layout)
        textEdit = QTextEdit()
        newTable = QTableWidget()
        layout.addWidget(textEdit, 0, 0, 2, 5)
        layout.addWidget(QPushButton('Run'), 1, 0, 1, 1)
        layout.addWidget(newTable, 2, 0, 2, 5)
        #CTC Clendar
        ctc_calendar = QWidget()
        calendar_layout =  QGridLayout()
        ctc_calendar.setLayout(calendar_layout)
        list_box = QListWidget()
        FacilityNames.fNames(fname)

        #list file from the path
        #varList = ['juma', 'mussa', 'ally']
        '''

        for names in os.listdir():
            # file = os.listdir(os.getcwd())
            print(names)
            name, ext = os.path.splitext(names)
            # try:
            if ext == ".mdb":
                destinationpath = f"{filelist}{'\\'}{name}{ext}"
                conn_str1 = (r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
                             f"DBQ={destinationpath}")

                conn = pyodbc.connect(conn_str1)

                cur = conn.cursor()
                cur.execute("SELECT * FROM tblConfig")
                global countRow
                countRow = 0
                excel_df['id'] = excel_df['HFR Code']
                excel_df.index = excel_df['id']
                for row in cur.fetchall():
                    # ----------------------------------------------------------------------------------------PWANI----------------------------------------------------------------------------------------

                    data = excel_df.loc[row[7], 'Facility Name']
                    datalist.append(data)
                    # print(data)
                    return list(datalist)'''
        #list_box.addItems(os.listdir(os.getcwd()))
        list_box.addItems(FacilityNames.fNames(fname))
        #list_box.addItems(datalist)
        #print(FacilityNames.fNames(fname))
        calendar_layout.addWidget(list_box, 0,0,2,0)
        show_calendar = QTableWidget()
        calendar_layout.addWidget(show_calendar, 0,1,2,4)

        #
        tab.addTab(run_own_query, 'Run Query')
        tab.addTab(ctc_calendar, 'CTC Calendar')
        main_layout.addWidget(tab, 1, 0, 4, 4)




        #self.text_edit = QTextEdit(self)
        #self.setCentralWidget(self.text_edit)

        # setting menu
        menu_bar = self.menuBar()

        file_menu = menu_bar.addMenu('&File')
        edit_menu = menu_bar.addMenu('&Edit')
        help_menu = menu_bar.addMenu('&Help')

        file_menu.addAction('New', lambda: self.text_edit.clear())
        file_menu.addAction('Open', lambda: print('Open'))
        file_menu.addAction('Exit', self.destroy)

        undo_action = QAction(QIcon('C:/THPS/Analyzer/Redo_Rtl.512.ico'), 'Undo', self)
        undo_action.setShortcut('Ctrl+Z')
        undo_action.triggered.connect(textEdit.undo)
        edit_menu.addAction(undo_action)

        redo_action = QAction(QIcon('C:/THPS/Analyzer/redo.512.ico'), 'Redo', self)
        redo_action.setShortcut('Ctrl+Y')
        redo_action.triggered.connect(textEdit.redo)
        edit_menu.addAction(redo_action)

        self.show()
        #def getValue():
         #   print(textEdit.toPlainText())




        #textEdit.textChanged.connect('printValue')

if __name__ == '__main__':
        app = QApplication(sys.argv)
        window = MainWindow()
        sys.exit(app.exec())



