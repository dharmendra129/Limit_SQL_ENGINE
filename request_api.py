
import os
import json
import requests
from dotenv import load_dotenv

# Load environment variables
load_dotenv(override=True)

BASE_URL = os.getenv("BASE_URL")
USERNAME = os.getenv("USERNAME")
PASSWORD = os.getenv("PASSWORD")
JSON_FILE = os.getenv("JSON_FILE")

# Validate environment variables
if not all([BASE_URL, USERNAME, PASSWORD, JSON_FILE]):
    raise ValueError("Missing required environment variables in .env file")


def get_token():
    url = f"{BASE_URL.rstrip('/')}/api/v1/auth/authenticate"

    headers = {
        'Content-Type': 'application/json'
    }
    payload = {
        "username": USERNAME,
        "password": PASSWORD,
        "action": 1
    }

    resp = requests.post(url,headers=headers, json=payload, timeout=60)
    print(resp.content)
    resp.raise_for_status()

    login_data = resp.json()

    # Update the key if your API uses a different token field
    token = login_data.get("token")

    if not token:
        raise ValueError(f"Token not found in login response: {login_data}")

    print("Authentication successful")
    return token


def send_release(token):
    # Read JSON file
    with open(JSON_FILE, "r", encoding="utf-8") as f:
        data = json.load(f)

    url = f"{BASE_URL.rstrip('/')}/api/v1/limit/release-details/process-batch"

    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json",
        "Accept": "application/json"
    }

    resp = requests.post(
        url,
        json=data,
        headers=headers,
        timeout=120
    )
    print(resp.json)
    print(resp.content)
    print(resp.status_code)
    exit()
    print("Status Code:", resp.status_code)
    print("Response:")

    try:
        print(json.dumps(resp.json(), indent=4))
    except ValueError:
        print(resp.text)

    resp.raise_for_status()


if __name__ == "__main__":
    token = get_token()
    print(token)
    send_release(token)
