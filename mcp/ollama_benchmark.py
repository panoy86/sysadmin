import requests, time

start = time.time()
resp = requests.post("http://localhost:11434/api/generate", json={
    "model": "llama3.2:8b",
    "prompt": "Explain quantum computing in 200 words",
    "stream": False
})
data = resp.json()
tokens = data["eval_count"]
duration = time.time() - start
print(f"{tokens / duration:.2f} tokens/sec")
