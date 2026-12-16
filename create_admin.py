
from werkzeug.security import generate_password_hash
from db import get_db_connection

username = input("Enter admin username: ")
password = input("Enter admin password: ")

password_hash = generate_password_hash(password)

connection = get_db_connection()
cursor = connection.cursor()

sql = """
INSERT INTO admin_users (username, password_hash)
VALUES (%s, %s)
"""

cursor.execute(sql, (username, password_hash))
connection.commit()

cursor.close()
connection.close()

print("Admin account created successfully!")
