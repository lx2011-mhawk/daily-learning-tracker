import json
from pydantic import BaseModel

system_msg = "Answer in one short sentence."
user_msg = "What is RAG?"
messages = [
    {"role": "system", "content": system_msg},
    {"role": "user", "content": user_msg},
]
print("messages:", len(messages), "roles:", [m["role"] for m in messages])

class Summary(BaseModel):
    topic: str
    points: list[str]
    confidence: float

raw_json = '{"topic": "Python", "points": ["lists", "dicts"], "confidence": 0.9}'
parsed = Summary.model_validate(json.loads(raw_json))
print("validated:", parsed.topic, parsed.points, parsed.confidence)

text = "Python is easy to learn and widely used for data, APIs, and AI apps. Chunking splits long text into small pieces for RAG search."
words = text.split()
size, overlap = 8, 2
chunks = [" ".join(words[i:i + size]) for i in range(0, len(words), size - overlap)]
print("chunks:", len(chunks))
for idx, c in enumerate(chunks, 1):
    print(f"  chunk {idx}:", c)
