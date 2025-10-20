import google.generativeai as genai

# Replace with your API key
API_KEY = "api"
genai.configure(api_key=API_KEY)

try:
    # List all available models your API key can access
    models = genai.list_models()
    
    print("✅ Models your API key can access:")
    for m in models:
        print(f"- {m.name}: {getattr(m, 'description', 'No description')}")
        print(f"  Supported methods: {m.supported_generation_methods}")

except Exception as e:
    print("❌ Could not retrieve models:", e)
