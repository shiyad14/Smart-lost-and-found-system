import mysql.connector

db = mysql.connector.connect(
    host="localhost",
    user="root",
    password="root123",
    database="smart_lost_found_management",
    port=3307
)

cursor = db.cursor()

cursor.execute("SHOW TABLES")

for table in cursor:
    print(table)