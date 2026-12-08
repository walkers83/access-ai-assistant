
import json
import urllib.request

MODEL = "llama3.2:3b"
OLLAMA_URL = "http://localhost:11434/api/generate"


def ask_ollama(question, context=""):
    prompt = f"""
    You are Access AI Assistant Pro,
    developed by Stephan Walker.

    You specialize in Microsoft Access,
    database management, SQL, and data analysis.

    Database records:
    {context}

    User question:
    {question}

    Provide an accurate and professional answer.
    Do not invent database records.
    """

    payload = {
        "model": MODEL,
        "prompt": prompt,
        "stream": False
    }

    request = urllib.request.Request(
        OLLAMA_URL,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"}
    )

    with urllib.request.urlopen(
        request, timeout=180
    ) as response:
        result = json.loads(response.read().decode("utf-8"))

    return result["response"]


if __name__ == "__main__":
    try:
        print("Testing Ollama AI...")
        answer = ask_ollama(
            "Explain the benefits of Microsoft Access."
        )
        print(answer)

    except Exception as error:
        print("Ollama AI error:", error)
