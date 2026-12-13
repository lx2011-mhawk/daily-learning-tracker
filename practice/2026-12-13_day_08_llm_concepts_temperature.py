import time
import numpy as np
import tiktoken
from sklearn.feature_extraction.text import CountVectorizer
from sklearn.naive_bayes import MultinomialNB

texts = ["win free money now", "meeting at 4pm", "claim your prize today", "project report attached"]
labels = [1, 0, 1, 0]
vec = CountVectorizer()
X = vec.fit_transform(texts)
t0 = time.perf_counter()
clf = MultinomialNB().fit(X, labels)
train_ms = (time.perf_counter() - t0) * 1000
t1 = time.perf_counter()
pred = int(clf.predict(vec.transform(["free prize waiting"]))[0])
infer_ms = (time.perf_counter() - t1) * 1000
print("trad ai pred:", pred, "train ms:", round(train_ms, 2), "infer ms:", round(infer_ms, 2))

q = np.array([1.0, 0.8, 0.1])
k1 = np.array([0.9, 0.7, 0.2])
k2 = np.array([0.1, 0.2, 0.9])
print("attention match:", round(float(np.dot(q, k1)), 2), "vs", round(float(np.dot(q, k2)), 2))

logits = np.array([2.5, 1.5, 0.2])
for temp in [0.2, 1.0]:
    scaled = np.exp(logits / temp)
    probs = np.round(scaled / scaled.sum(), 3)
    print(f"temp={temp}:", probs.tolist())

base_cfg = {"model": "small-llm-7b", "params": "7B", "temperature": 0.7, "top_p": 0.9, "max_tokens": 200, "context_window": 4096, "fine_tuned": False}
tuned_cfg = {**base_cfg, "model": "support-llm-7b-ft", "temperature": 0.2, "fine_tuned": True}
enc = tiktoken.get_encoding("cl100k_base")
prompt_tokens = len(enc.encode("Summarize sales report for Q4"))
remaining = tuned_cfg["context_window"] - prompt_tokens - tuned_cfg["max_tokens"]
print("model:", tuned_cfg["model"], "params:", tuned_cfg["params"], "remaining ctx:", remaining)
