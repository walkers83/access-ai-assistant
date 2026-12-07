import pyodbc

database = r"C:\Users\walkers8\OneDrive - Lansing Community College\Documents\practice.accdb"

print("================================")
print("      ACCESS AI ASSISTANT")
print("    Developed by Stephan Walker")
print("================================")

try:
    connection = pyodbc.connect(
        r"DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};"
        f"DBQ={database};"
        "READONLY=1;"
    )

    cursor = connection.cursor()

    while True:
        print("\n1. Show all customers")
        print("2. Search customers by city")
        print("3. Exit")

        choice = input("\nSelect an option: ")

        if choice == "1":
            cursor.execute("SELECT * FROM [Customer]")

        elif choice == "2":
            city = input("Enter city: ")
            cursor.execute(
                "SELECT * FROM [Customer] WHERE [City] = ?",
                (city,)
            )

        elif choice == "3":
            print("Thank you for using Access AI Assistant!")
            break

        else:
            print("Invalid option.")
            continue

        rows = cursor.fetchall()

        if not rows:
            print("No customers found.")

        for row in rows:
            print(row)

    cursor.close()
    connection.close()

except pyodbc.Error as error:
    print("Database error:", error)
