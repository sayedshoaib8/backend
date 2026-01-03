from app import app
import json

payload = {
    "name": "Test User",
    "email": "test@example.com",
    "phone": "1234567890",
    "message": "This is a test message",
    "source": "Website Enquiry"
}

with app.test_client() as client:
    resp = client.post('/send-mail', json=payload)
    print('STATUS', resp.status_code)
    try:
        print('JSON', resp.get_json())
    except Exception:
        print('RAW', resp.data)
