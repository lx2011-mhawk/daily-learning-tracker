from datetime import date
import sqlite3
import pandas as pd

today = date(2026, 12, 9)
print("today:", today.strftime("%d-%b-%Y"))

names = ["  asha ", "raj", " NEHA "]
clean = [n.strip().title() for n in names]
print("clean:", clean)

df = pd.DataFrame({
    "customer": [" asha", "raj ", "asha", "neha "],
    "order_date": ["2026-12-01", "2026-12-02", "2026-12-02", "2026-12-03"],
    "amount": [250, 400, 150, 300],
})
df["customer"] = df["customer"].str.strip().str.title()
df["order_date"] = pd.to_datetime(df["order_date"])
df["day"] = df["order_date"].dt.day_name()
print(df)

conn = sqlite3.connect(":memory:")
conn.execute("CREATE TABLE items (name TEXT, price INT)")
conn.executemany("INSERT INTO items VALUES (?, ?)", [("pen", 10), ("book", 120), ("bag", 450)])
print(conn.execute("SELECT * FROM items WHERE price > 50").fetchall())
conn.close()
