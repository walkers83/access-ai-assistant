import pyodbc

database = r"C:\Users\walkers8\OneDrive - Lansing Community College\Documents\practice.accdb"

try:
    connection = pyodbc.connect(
        r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
        f"DBQ={database};"
        "READONLY=1;"
    )

    cursor = connection.cursor()

    print("Connected to Microsoft Access!")

    cursor.execute("SELECT * FROM [Customer]")

    for row in cursor.fetchall():
        print(row)

    cursor.close()
    connection.close()

    print("Database test completed!")

except pyodbc.Error as error:
    print("Database connection error:")
    print(error)
