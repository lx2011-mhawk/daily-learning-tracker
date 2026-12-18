import tiktoken
import json

def fake_llm_call(messages, model="gpt-3.5-turbo"):
    return {
        "id": "chatcmpl-123",
        "object": "chat.completion",
        "model": model,
        "choices": [{
            "index": 0,
            "message": {"role": "assistant", "content": "RAG finds similar text using embeddings and cosine similarity."},
            "finish_reason": "stop"
        }],
        "usage": {"prompt_tokens": 25, "completion_tokens": 12, "total_tokens": 37}
    }

messages = [
    {"role": "system", "content": "Answer briefly."},
    {"role": "user", "content": "How does RAG work?"}
]

enc = tiktoken.encoding_for_model("gpt-3.5-turbo")
text = " ".join(m["content"] for m in messages)
token_count = len(enc.encode(text))
print(f"Input tokens: {token_count}")

response = fake_llm_call(messages)
print("Response JSON:", json.dumps(response, indent=2))

content = response["choices"][0]["message"]["content"]
usage = response["usage"]
print(f"Answer: {content}")
print(f"Tokens used - prompt: {usage['prompt_tokens']}, completion: {usage['completion_tokens']}")
