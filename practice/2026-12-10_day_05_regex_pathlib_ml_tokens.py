import os
import re
import json
from pathlib import Path
from datetime import datetime, timedelta
from collections import Counter
import tiktoken
from sklearn.linear_model import LinearRegression
from sklearn.model_selection import train_test_split

text = "Contact: asha12@gmail.com, Order #4582, Phone: 9876543210"
print("emails:", re.findall(r"[\w.-]+@[\w.-]+", text))
print("masked:", re.sub(r"\d", "*", "9876543210"))

folder = Path("practice")
print("files:", [p.name for p in folder.glob("*.py")], os.path.exists("practice"))

dt = datetime.strptime("2026-12-10", "%Y-%m-%d")
print("plus 7 days:", (dt + timedelta(days=7)).strftime("%Y-%m-%d"))

payload = {"user": "Asha", "topics": ["Regex", "ML", "Tokens"]}
print(json.dumps(payload, indent=2))

X = [[1], [2], [3], [4], [5], [6]]
y = [25, 40, 55, 70, 85, 100]
X_train, X_test, y_train, y_test = train_test_split(X, y, test_size=0.33, random_state=42)
model = LinearRegression().fit(X_train, y_train)
print("preds:", [round(float(p), 1) for p in model.predict(X_test)])

review = "AI is great and AI helps build smart tools"
words = review.lower().split()
print("top words:", Counter(words).most_common(2))

enc = tiktoken.get_encoding("cl100k_base")
prompt = "Hello AI world, learning tokens and context windows!"
tokens = enc.encode(prompt)
max_ctx = 10
print("tokens:", len(tokens), "fits ctx:", len(tokens) <= max_ctx, "first 4:", enc.decode(tokens[:4]))
