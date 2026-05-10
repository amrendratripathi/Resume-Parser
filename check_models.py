import google.generativeai as genai

API_KEY = "AIzaSyBYdISPy_tVSSAwDhLFjbjDQYoXw8p3rrg"
genai.configure(api_key=API_KEY)

print("Available models:")
for model in genai.list_models():
    print(f"  - {model.name}")
