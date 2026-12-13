
from dotenv import load_dotenv
from openai import OpenAI

load_dotenv()

try:
    client = OpenAI()

    response = client.responses.create(
        model="gpt-6.2-astra",
        input="Say Hello! OpenAI API is connected successfully."
    )

    print("SUCCESS! OpenAI API Connected.")
    print(response.output_text)

except Exception as e:
    print("ERROR:", e)
