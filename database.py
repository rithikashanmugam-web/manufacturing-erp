import sqlite3

def init_db():
    conn = sqlite3.connect('erp.db')
    cursor = conn.cursor()
    
    # Create Production Table
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS production (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            date TEXT NOT NULL,
            material_name TEXT NOT NULL,
            quantity REAL NOT NULL
        )
    ''')
    
    # Create Sales Table
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS sales (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            date TEXT NOT NULL,
            material_name TEXT NOT NULL,
            quantity REAL NOT NULL
        )
    ''')
    
    conn.commit()
    conn.close()

if __name__ == "__main__":
    init_db()
    print("Database initialized successfully!")