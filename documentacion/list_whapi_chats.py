import requests
import os
from dotenv import load_dotenv

load_dotenv()

WHAPI_TOKEN = os.environ.get('WHAPI_TOKEN')

def list_chats():
    url = "https://gate.whapi.cloud/chats"
    params = {
        "count": 50
    }
    headers = {
        "Authorization": f"Bearer {WHAPI_TOKEN}"
    }
    
    resp = requests.get(url, params=params, headers=headers)
    if resp.status_code != 200:
        print(f"Error: {resp.text}")
        return
    
    data = resp.json()
    chats = data.get('chats', [])
    print(f"Total chats from WHAPI: {len(chats)}")
    for chat in chats:
        c_id = chat.get('id', '')
        c_name = chat.get('name', 'No Name')
        print(f"ID: {c_id:30} | Name: {c_name}")

if __name__ == "__main__":
    list_chats()
