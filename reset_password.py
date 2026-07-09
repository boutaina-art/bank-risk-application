import sqlite3
from werkzeug.security import generate_password_hash

# مسار قاعدة البيانات
db_path = "instance/admin_dashboard.db"

# كلمة السر الجديدة
new_password = "Admin12345"

# إنشاء الـ hash
hashed_password = generate_password_hash(new_password)

# الاتصال بقاعدة البيانات
conn = sqlite3.connect(db_path)
cursor = conn.cursor()

# تغيير كلمة سر المدير فقط
cursor.execute(
    "UPDATE user SET password = ? WHERE username = ?",
    (hashed_password, "admin")
)

conn.commit()
conn.close()

print("✅ تم تغيير كلمة سر المدير بنجاح.")
print("اسم المستخدم: admin")
print("كلمة السر الجديدة:", new_password)