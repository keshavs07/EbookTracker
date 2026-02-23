import sys
import sqlite3
import openpyxl
from PyQt6 import QtWidgets, QtGui
from PyQt6.QtWidgets import *
from PyQt6.QtCore import Qt
from googletrans import Translator
from PyQt6.QtGui import QPalette, QColor


# working fine
def create_tables(db_cursor,filename):
    workbook = openpyxl.load_workbook(filename)
    sheet = workbook["PA-Rights"]
    fields = [cell.value for cell in sheet[3][1:]]

    db_cursor.execute("""
        CREATE TABLE IF NOT EXISTS ebooks (Title Text)
    """)
    for col in fields:
        if col==None:
            break
        col=col.replace(".","")
        col=col.replace("\'","")
        col=col.replace(" ","_")
        col=col.replace("-","_")
        db_cursor.execute('ALTER TABLE ebooks ADD COLUMN {} TEXT'.format(col))


# working fine
def import_excel(filename, db_cursor):
    workbook = openpyxl.load_workbook(filename)
    sheet = workbook["PA-Rights"]
    conn = sqlite3.connect('ebooks.db')
    cursor = conn.cursor()
    create_tables(cursor,filename)  
     


    fields = [
        cell.value.replace(".", "").replace("\'", "").replace(" ", "_").replace("-", "_") 
        for cell in sheet[3][0:] if cell.value is not None 
    ]
    
    placeholders = ['?'] * len(fields)  # Initial placeholders
   
    column_values = []
    for row in sheet.iter_rows(min_row=4, min_col=1,max_col=84):
        new_row = []
        for cell in row:
            if cell.value is None:
                new_row.append("NULL")  # Handle None values directly
            else:
                new_row.append(cell.value)
            
        column_values.append(new_row)

    sql_query = f"INSERT INTO ebooks ({', '.join(fields)}) VALUES ({', '.join(placeholders)})" 
    db_cursor.executemany(sql_query, column_values) 


# working fine
def fetch_universities():
    conn = sqlite3.connect('ebooks.db')
    cursor = conn.cursor()
    cursor.execute("PRAGMA table_info('ebooks')")
    university = [row[1] for row in cursor.fetchall() if row[1].lower().endswith('univ')]
    conn.close()
    return university


class Settings(QtWidgets.QMainWindow):
    def __init__(self):
        super().__init__()
        print("working")
        self.setStyleSheet(open('style1.css').read())
        self.setWindowTitle("Ebook Tracker")
        self.search_label = QtWidgets.QLabel("University:")        
        self.layout = QtWidgets.QGridLayout()
        self.setMinimumSize(600,500)
        self.setMaximumSize(500,500)
        self.sett = QtWidgets.QLabel("SETTINGS")
        self.sett.setAlignment(Qt.AlignmentFlag.AlignRight)
        self.sett.setStyleSheet("QLabel { background-color:skyblue; font-size:30px; height:40px; color:white; padding-right:10px; padding-top:8px; }")
        self.upload_button = QtWidgets.QPushButton("Upload Excel")
        self.update_button = QtWidgets.QPushButton("Update Excel")
        self.upload_button.clicked.connect(self.upload_excel)
        self.update_button.clicked.connect(self.update_excel)
        self.layout.addWidget(self.upload_button, 4, 0,1,2)
        self.layout.addWidget(self.sett,0,0,1,4)
        self.layout.addWidget(self.update_button, 5, 0,1,2)
        self.layout.addWidget(self.search_label, 2, 0)
        self.university_dropdown = QtWidgets.QComboBox()
        self.layout.addWidget(self.university_dropdown, 1, 0,1,2)
        self.Link1 = QtWidgets.QLabel("<a href='https://github.com/eppenney/eBook-Perpetual-Access-Rights-Tracker'>Github</a>")  
        self.Link2 = QtWidgets.QLabel("<a href='https://library.upei.ca/test-page-ebooks-perpetual-access-project'>CRKN Website</a>")  
        self.Link3 = QtWidgets.QLabel("<a href='https://docs.google.com/document/d/1WpkBks878B0UqZ4B9M9x2_BvXOmELUYcu7Ka0_GFJaY/edit'>Documentation</a>")  
       
        self.Lang = QtWidgets.QComboBox()
        self.Lang.addItems(['Select Language','English','French'])
        self.Theme = QtWidgets.QComboBox()
        self.Theme.addItems(['Select Theme','Light','Dark'])
        self.back_button = QtWidgets.QPushButton("Back")
        self.back_button.setStyleSheet("QPushButton {padding-bottom:3px; padding-top:3px; margin-left:2px; background-color:white; color:black; height:20px; width:20px; border-radius:5px;}")
        self.back_button.clicked.connect(self.Home)
        self.layout.addWidget(self.back_button, 0, 0)
        self.layout.addWidget(self.Lang,2,0,1,2)
        self.layout.addWidget(self.Theme,3,0,1,2)
        
        self.Link1.setOpenExternalLinks(True) 
        self.Link2.setOpenExternalLinks(True)
        self.Link3.setOpenExternalLinks(True) 
        self.layout.addWidget(self.Link1,6,0,1,3)
        self.layout.addWidget(self.Link2,7,0,1,3)
        self.layout.addWidget(self.Link3,8,0,1,3)
        self.Lang.currentIndexChanged.connect(self.Language_choose)
        self.Theme.currentIndexChanged.connect(self.changeTheme)
        self.c=self.Lang.currentText()
        
        
        universities = fetch_universities()
        self.university_dropdown.addItems(universities)
        central_widget = QtWidgets.QWidget()
        central_widget.setLayout(self.layout)
        self.setCentralWidget(central_widget)
    def Language_choose(self):
        translator = Translator()
        self.c=self.Lang.currentIndex()  
        if self.c==1:
            translated_text = translator.translate("Back", src='fr', dest='en')
            print(translated_text.text)
        elif self.c==2:
            translated_text = translator.translate("Dos", src='en', dest='fr')
            print(translated_text.text)
    def changeTheme(self):
        self.t = self.Theme.currentIndex()
        if self.t==1:
             self.setStyleSheet(open('style1.css').read())
        elif self.t==2:
            self.setStyleSheet(open('style2.css').read())
            self.back_button.setStyleSheet("QPushButton {padding-bottom:3px; padding-top:3px; margin-left:2px; background-color:black; color:white; height:20px; width:20px; border-radius:5px;}")

    def Home(self):
        university = self.university_dropdown.currentText()  
        self.e = EbookTracker(university)
        self.e.show()
        self.close()
    def update_excel(self):
        conn = sqlite3.connect('ebooks.db')
        cursor = conn.cursor()
        cursor.execute("drop table ebooks")
        self.filename, _ = QtWidgets.QFileDialog.getOpenFileName(self, "Open Excel File", filter="Excel Files (*.xlsx)")
        if self.filename:

            import_excel(self.filename, cursor)
            
            QtWidgets.QMessageBox.information(self, "Success", "Excel file imported successfully!")
            conn.commit()
            conn.close()
            universities = fetch_universities()
            self.university_dropdown.addItems(universities)




    def upload_excel(self):
        self.filename, _ = QtWidgets.QFileDialog.getOpenFileName(self, "Open Excel File", filter="Excel Files (*.xlsx)")
        if self.filename:
            conn = sqlite3.connect('ebooks.db')
            cursor = conn.cursor()
            import_excel(self.filename, cursor)
            
            QtWidgets.QMessageBox.information(self, "Success", "Excel file imported successfully!")
            conn.commit()
            conn.close()

            universities = fetch_universities()
            self.university_dropdown.addItems(universities)


class EbookTracker(QtWidgets.QMainWindow):
    def __init__(self,uni):
        super().__init__()
        print(uni)
        self.uni=uni
        self.setWindowTitle("Ebook Tracker")
        self.setStyleSheet(open('style.css').read())
        conn = sqlite3.connect('ebooks.db')
        cursor = conn.cursor()
        cursor.execute("PRAGMA table_info('ebooks')")
        self.fields = [row[1] for row in cursor.fetchmany(5)]
        
        self.layout = QtWidgets.QGridLayout()
        # self.setMinimumSize(800,500)
        # Disable maximize button using window flags
        self.setWindowFlags(self.windowFlags() & ~Qt.WindowType.WindowMaximizeButtonHint)


        self.search_button = QtWidgets.QPushButton("Search")
        self.search_button.clicked.connect(self.search_ebooks)



        self.epat = QtWidgets.QLabel("ePAT")
        self.epat.setAlignment(Qt.AlignmentFlag.AlignRight)
        self.epat.setStyleSheet("QLabel { background-color:skyblue; font-size:70px; height:40px; color:white; padding-right:10px; padding-top:8px; }")
        self.layout.addWidget(self.epat,0,0,1,7)

        self.setting = QtWidgets.QPushButton("Settings")
        self.setting.setStyleSheet("QPushButton {padding-bottom:3px; padding-top:3px; margin-left:2px; background-color:white; color:black; height:20px; width:45px; border-radius:5px;}")
        self.setting.clicked.connect(self.setting_page)
        self.layout.addWidget(self.setting, 0, 0)

        
        
        self.add_title_button = QtWidgets.QPushButton("+")
        self.add_title_button.clicked.connect(self.add_title_field)
        self.remove_title_button = QtWidgets.QPushButton("-")
        self.remove_title_button.clicked.connect(self.remove_title_field)
        self.search_by = QtWidgets.QComboBox()
        self.search_by.addItems(self.fields)
        # self.title_label = QtWidgets.QLabel("Search:")
        self.title_input = QtWidgets.QLineEdit()
        self.title_fields = [self.title_input]  # Start with the initial field
        self.drop_fields = []
        self.search_fields=[self.search_by]
        self.layout.addWidget(self.title_input, 1, 0,1,3)
        self.layout.addWidget(self.setting,0,1)
        # self.layout.addWidget(self.title_label, 2, 0)
        # layout.addWidget(self.title_input, 1, 1)
        self.layout.addWidget(self.search_button, 1, 5, 1, 2)
        # Update Layout 
        self.layout.addWidget(self.add_title_button, 2, 5)  
        self.layout.addWidget(self.remove_title_button, 2, 6) 
        # self.layout.addWidget(self.and_or_dropdown, 2, 2)
        self.layout.addWidget(self.search_by, 1, 4)

        # Container for dynamic text fields
        self.title_input_container = QtWidgets.QVBoxLayout()  
        self.title_input_container.setContentsMargins(0, 5, 0, 0)  # Top margin
        self.title_drop_container = QtWidgets.QVBoxLayout()  
        self.title_drop_container.setContentsMargins(0, 5, 0, 0) 
        self.search_by_container = QtWidgets.QVBoxLayout()  
        self.search_by_container.setContentsMargins(0, 5, 0, 0) 
        spacer = QSpacerItem(0, 2, QSizePolicy.Policy.MinimumExpanding, QSizePolicy.Policy.MinimumExpanding)
        self.title_input_container.addItem(spacer)
        self.title_drop_container.addItem(spacer)
        self.search_by_container.addItem(spacer)
        self.layout.addLayout(self.title_input_container, 1, 1, len(self.title_fields), 2)  # Add it below the title input
        self.layout.addLayout(self.title_drop_container, 1, 0, len(self.drop_fields), 1)
        self.layout.addLayout(self.search_by_container,1,3,len(self.search_by),1)
        central_widget = QtWidgets.QWidget()
        central_widget.setLayout(self.layout)
        self.setCentralWidget(central_widget)

        # self.university_dropdown = QtWidgets.QComboBox()
        # layout.addWidget(self.university_dropdown, 0, 2) 
        # self.populate_university_dropdown() 

    
    # working fine 
    def setting_page(self):
        self.s=Settings()
        self.close()
        self.s.show()
        
    def populate_university_dropdown(self):
        universities = fetch_universities()
        self.university_dropdown.addItems(universities)
        
 
    # working fine


    def add_title_field(self):
        new_field = QtWidgets.QLineEdit()
        new_drop = QtWidgets.QComboBox()
        new_drop.addItems(["AND", "OR"])
        new_search_by = QtWidgets.QComboBox()
        new_search_by.addItems(self.fields)
        self.title_fields.append(new_field)
        self.drop_fields.append(new_drop)
        self.search_fields.append(new_search_by)
        self.title_input_container.addWidget(new_field)  # Add to the container layout
        self.title_drop_container.addWidget(new_drop)
        self.search_by_container.addWidget(new_search_by)
        
        self.layout.addWidget(new_field, len(self.title_fields), 1,1,2)
        self.layout.addWidget(new_drop, len(self.drop_fields)+1 , 0,1,1)
        self.layout.addWidget(new_search_by,len(self.search_fields),4)
        

        
    def remove_title_field(self):
        
        if len(self.title_fields) > 1:
            field_to_remove = self.title_fields.pop()
            self.title_input_container.removeWidget(field_to_remove)  # Remove from the container layout
            field_to_remove.deleteLater()  # Clean up the widget
            # Adjust the layout (assuming your layout variable is named 'layout')
            self.layout.removeWidget(field_to_remove)
            self.layout.removeItem(self.title_input_container)

# Step 2: Insert the layout into the main layout at the desired position
            self.layout.addLayout(self.title_input_container, 1, 1, self.layout.rowCount()-2, 1)
            # self.title_input_container.parentWidget().layout().update()
            field_to_remove = self.drop_fields.pop()
            self.title_drop_container.removeWidget(field_to_remove)  # Remove from the container layout
            field_to_remove.deleteLater()  # Clean up the widget
            # Adjust the layout (assuming your layout variable is named 'layout')
            self.layout.removeWidget(field_to_remove)
            self.layout.removeItem(self.title_drop_container)
            field_to_remove=self.search_fields.pop()
            self.search_by_container.removeWidget(field_to_remove)
            field_to_remove.deleteLater()
            self.layout.removeWidget(field_to_remove)
            self.layout.removeItem(self.search_by_container)
# Step 2: Insert the layout into the main layout at the desired position
            self.layout.addLayout(self.title_drop_container, 1, 1, self.layout.rowCount()-2, 1)
            self.layout.addLayout(self.search_by_container, 1, 1, self.layout.rowCount()-2, 1)
            self.setWindowFlags(self.windowFlags() & ~Qt.WindowType.WindowMaximizeButtonHint)
            




    def search_ebooks(self):
        # university = self.university_dropdown.currentText()  
        # title = self.title_input.text()

        title_parts = [field.text() for field in self.title_fields]
        drop_parts = [field.currentText() for field in self.drop_fields]
        # search_operator = self.and_or_dropdown.currentText()
        drop_parts.insert(0,"")
        search=[field.currentText() for field in self.search_fields]

        conn = sqlite3.connect('ebooks.db')
        cursor = conn.cursor()

        # Convert university name to column name (replace spaces, etc.)
        column_name = self.uni.replace(" ", "_").replace("-", "_") 
        if column_name=="":

            self.alert = QMessageBox()
            self.alert.setText('Please Select University From Setting')
            self.alert.exec()
            self.alert.close()


        else:
            where_clauses = []
            for i in range(len(title_parts)):
                # print("part=", part)
                # Escape single quotes by doubling them
                title_parts[i] = title_parts[i].replace("'", "''")
                
                where_clauses.append(f"{search[i]} LIKE '%{title_parts[i]}%'")
            where_clause = f" {drop_parts[i]} ".join(where_clauses)
            print("where_clause=", where_clause)

            cursor.execute(f"SELECT {column_name},title,Publisher,Platform_YOP,Platform_eISBN,OCN FROM ebooks WHERE {where_clause}")
            

            # cursor.execute(f"select {column_name} from ebooks where title = ?", (title,))

            result = cursor.fetchall()
            self.r = Result(result,self.uni)
            self.r.show()
            self.close()
            # for val in result:
            #     print(val[0],val[1],val[2],val[3],val[4],val[5],sep=" ")
            conn.close()

        
class Result(QtWidgets.QMainWindow):
    def __init__(self,result,column_name):
        super().__init__()
        self.setStyleSheet(open('style3.css').read())
        self.uni=column_name
        self.layout = QtWidgets.QGridLayout()
        self.setWindowFlags(self.windowFlags() & ~Qt.WindowType.WindowMaximizeButtonHint)
        self.back_button = QtWidgets.QPushButton("Back")
        self.back_button.setStyleSheet("QPushButton { width:30px; height:50px; }")
        self.back_button.clicked.connect(self.Home)
        self.layout.addWidget(self.back_button, 0,0)
        self.result_label = QtWidgets.QLabel("")
        self.layout.addWidget(self.result_label,1, 0)
        central_widget = QtWidgets.QWidget()
        central_widget.setLayout(self.layout)
        self.setCentralWidget(central_widget)
        if result:
            # Create the HTML table
            html_table = "<table border='1' style='background:white; border:solid'>"
            # Add table headers
            html_table += "<tr><th>"+column_name+"</th><th>Title</th><th>Publisher</th><th>Platform_YOP</th><th>Platform_eISBN</th><th>OCN</th></tr>"
            # Add table rows
            for val in result:
                html_table += "<tr>"
                for item in val:
                    html_table += f"<td>{item}</td>"
                html_table += "</tr>"
            html_table += "</table>"
            self.result_label.setText(html_table)
        else:
            self.result_label.setText("Record not found")
    def Home(self):

        self.e = EbookTracker(self.uni)
        self.e.show()
        self.close()
if __name__ == "__main__":
    app = QtWidgets.QApplication(sys.argv)
    window = EbookTracker("")
    window.show()
    sys.exit(app.exec())
