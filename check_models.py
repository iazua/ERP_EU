from openai import OpenAI

client = OpenAI(
    base_url="http://localhost:1234/v1",
    api_key="lm-studio"  # dummy/local
)

models = client.models.list()

print("Available models:")
for m in models.data:
    print("-", m.id)