import sqlite3
import openpyxl
import os

DB_NAME = 'ebooks.db'

def get_db_connection():
    conn = sqlite3.connect(DB_NAME)
    conn.row_factory = sqlite3.Row
    return conn

def create_tables(db_cursor, filename):
    workbook = openpyxl.load_workbook(filename)
    sheet = workbook["PA-Rights"]
    fields = [cell.value for cell in sheet[3][1:]]

    db_cursor.execute("CREATE TABLE IF NOT EXISTS ebooks (Title TEXT)")
    for col in fields:
        if col is None:
            break
        col = str(col).replace(".", "").replace("'", "").replace(" ", "_").replace("-", "_")
        try:
            db_cursor.execute(f'ALTER TABLE ebooks ADD COLUMN {col} TEXT')
        except sqlite3.OperationalError:
            pass # Ignore if column already exists

def import_excel(filename):
    conn = sqlite3.connect(DB_NAME)
    cursor = conn.cursor()
    cursor.execute("DROP TABLE IF EXISTS ebooks")
    
    create_tables(cursor, filename)

    workbook = openpyxl.load_workbook(filename)
    sheet = workbook["PA-Rights"]

    fields = [
        str(cell.value).replace(".", "").replace("'", "").replace(" ", "_").replace("-", "_") 
        for cell in sheet[3][0:] if cell.value is not None 
    ]
    
    placeholders = ['?'] * len(fields)
    column_values = []
    
    for row in sheet.iter_rows(min_row=4, min_col=1, max_col=84):
        new_row = []
        for cell in row:
            if cell.value is None:
                new_row.append("NULL")
            else:
                new_row.append(str(cell.value))
        
        # Ensure the row size matches the fields length
        column_values.append(new_row[:len(fields)])

    sql_query = f"INSERT INTO ebooks ({', '.join(fields)}) VALUES ({', '.join(placeholders)})" 
    cursor.executemany(sql_query, column_values)
    conn.commit()
    conn.close()

def fetch_universities():
    if not os.path.exists(DB_NAME):
        return []
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute("PRAGMA table_info('ebooks')")
    university = [row[1] for row in cursor.fetchall() if row[1].lower().endswith('univ')]
    conn.close()
    return university

def fetch_all_fields():
    if not os.path.exists(DB_NAME):
        return []
    conn = get_db_connection()
    cursor = conn.cursor()
    cursor.execute("PRAGMA table_info('ebooks')")
    fields = [row[1] for row in cursor.fetchall()]
    conn.close()
    return fields