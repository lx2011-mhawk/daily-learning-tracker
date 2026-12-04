import numpy as np
import pandas as pd

marks = [75, 88, 62, 95, 81]
passed = [m for m in marks if m >= 75]
print("passed:", passed, "avg:", sum(marks) / len(marks))

def add_gst(price):
    return price + price * 0.18

print("final price:", add_gst(500))

temps = np.array([28, 31, 35, 29, 33])
print("hot days:", temps[temps > 30])
print("avg temp:", temps.mean())

df = pd.DataFrame({"name": ["Asha", "Raj", "Neha"], "sales": [400, 150, 300]})
df["bonus"] = df["sales"] * 0.1
print(df[df["sales"] >= 300])

orders = pd.DataFrame({"city": ["BLR", "MUM", "BLR"], "amount": [200, 150, 350]})
print(orders.groupby("city")["amount"].sum())
