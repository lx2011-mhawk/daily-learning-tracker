import pandas as pd
import matplotlib.pyplot as plt

students = pd.DataFrame({"name": ["Asha", "Raj", "Asha", "Neha"], "marks": [85, None, 85, 92]})
students = students.drop_duplicates()
students["marks"] = students["marks"].fillna(students["marks"].mean())
print(students)

users = pd.DataFrame({"id": [1, 2], "name": ["Asha", "Raj"]})
scores = pd.DataFrame({"id": [1, 2], "score": [88, 76]})
print(pd.merge(users, scores, on="id"))

items = ["Python", "NumPy", "Pandas"]
hours = [2, 1.5, 2.5]
plt.bar(items, hours)
plt.title("Study Hours")
plt.savefig("day_02_chart.png")
