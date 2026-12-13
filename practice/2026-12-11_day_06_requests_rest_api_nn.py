import requests
import numpy as np
from sklearn.neural_network import MLPClassifier

r = requests.get("https://jsonplaceholder.typicode.com/posts", params={"userId": 1}, timeout=10)
print("GET status:", r.status_code, "posts:", len(r.json()))

bad = requests.get("https://jsonplaceholder.typicode.com/posts/999999", timeout=10)
print("missing status:", bad.status_code)

post = requests.post("https://jsonplaceholder.typicode.com/posts", json={"title": "Day 06", "userId": 1}, timeout=10)
print("POST status:", post.status_code, "id:", post.json().get("id"))

status_map = {200: "OK", 201: "Created", 400: "Bad Request", 404: "Not Found", 500: "Server Error"}
print("404 means:", status_map[404])

x = np.array([2.0, 1.5])
w = np.array([0.8, 0.4])
out = max(0.0, float(np.dot(x, w) - 0.5))
print("neuron output:", round(out, 2))

X = [[0, 0], [0, 1], [1, 0], [1, 1]]
y = [0, 1, 1, 1]
clf = MLPClassifier(hidden_layer_sizes=(4,), solver="lbfgs", max_iter=500, random_state=42).fit(X, y)
print("nn pred [1, 0]:", int(clf.predict([[1, 0]])[0]))
