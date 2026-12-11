"""Test query endpoint and print full response including any error details."""
import http.client
import json

pre_id = "bf5ee1d1-6873-47e2-a290-84e4982aaf65"
post_id = "ed3ebd59-461c-4d92-a3e7-00bc04315263"

payload = json.dumps({"question": "Compare preload vs postload", "file_ids": [pre_id, post_id], "summary": False})
conn = http.client.HTTPConnection("localhost", 8000, timeout=300)
conn.request("POST", "/query/", body=payload, headers={"Content-Type": "application/json"})
resp = conn.getresponse()
status = resp.status
body = resp.read().decode()

print(f"HTTP {status}")
if status != 200:
    print("ERROR RESPONSE:")
    print(body[:3000])
else:
    data = json.loads(body)
    print(f"Status: {data.get('status')}")
    print(f"Output file: {data.get('output_file')}")
    print(f"Total records: {data.get('total_records')}")
    print(f"Truncated: {data.get('truncated')}")
    for sn, info in data.get("sheets", {}).items():
        print(f"  {sn}: {info['stats']}")
