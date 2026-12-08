import json
import pandas as pd

student = {"name": "Asha", "age": 21, "course": "Python"}
print(student["name"], student.get("city", "BLR"))

text = '{"item": "book", "price": 120, "qty": 3}'
order = json.loads(text)
print(order["item"], order["price"] * order["qty"])

prices = {"pen": 10, "book": 120, "bag": 450}
for k, v in prices.items():
    if v > 50:
        print(k, v)

nums = ["10", "abc", "25"]
for n in nums:
    try:
        print(int(n) * 2)
    except ValueError:
        print("bad value:", n)

df = pd.DataFrame({
    "name": ["Asha", "Raj", "Neha", "Kiran", "Meera"],
    "dept": ["IT", "HR", "IT", "Sales", "IT"],
    "salary": [60000, 45000, 75000, 50000, 68000],
})
print(df["dept"].value_counts())
print(df.sort_values("salary", ascending=False).head(3))
print(df.groupby("dept")["salary"].mean())
