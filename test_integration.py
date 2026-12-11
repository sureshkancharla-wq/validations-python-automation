"""Quick integration test — upload both files and run a comparison."""

import http.client
import json
import os
import uuid


def upload(filepath: str) -> dict:
    boundary = uuid.uuid4().hex
    filename = os.path.basename(filepath)
    with open(filepath, "rb") as f:
        filedata = f.read()
    body = (
        f"--{boundary}\r\n"
        f'Content-Disposition: form-data; name="files"; filename="{filename}"\r\n'
        f"Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n"
    ).encode() + filedata + f"\r\n--{boundary}--\r\n".encode()

    conn = http.client.HTTPConnection("localhost", 8000)
    conn.request("POST", "/files/upload", body=body, headers={
        "Content-Type": f"multipart/form-data; boundary={boundary}",
    })
    resp = conn.getresponse()
    return json.loads(resp.read())


def query(file_ids: list[str], question: str = "Compare preload vs postload", summary: bool = False) -> dict:
    payload = json.dumps({"question": question, "file_ids": file_ids, "summary": summary})
    conn = http.client.HTTPConnection("localhost", 8000, timeout=300)
    conn.request("POST", "/query/", body=payload, headers={"Content-Type": "application/json"})
    resp = conn.getresponse()
    return json.loads(resp.read())


if __name__ == "__main__":
    pre = "data/YMCA_W1A_CON_PTP_2301_Material_Master_Local_P_A_Preload_Mock-3.xlsx"
    post = "data/YMCA_W1A_CON_PTP_2301_Material_Master_Local_P_A_Postload_Mock-3.xlsx"

    print("=== Uploading preload ===")
    r1 = upload(pre)
    print(json.dumps(r1, indent=2)[:600])
    pre_id = r1["data"]["file_id"]

    print("\n=== Uploading postload ===")
    r2 = upload(post)
    print(json.dumps(r2, indent=2)[:600])
    post_id = r2["data"]["file_id"]

    print("\n=== Running sheet-wise comparison ===")
    result = query([pre_id, post_id])
    print(json.dumps(result, indent=2)[:2000])
    # Print summary, not all records
    for sheet, info in result.get("sheets", {}).items():
        print(f"\n  Sheet: {sheet}")
        print(f"    Stats: {info['stats']}")
        print(f"    Sample records: {len(info['records'])}")

    print(f"\n  Truncated: {result.get('truncated')}")
    print(f"  Total records: {result.get('total_records')}")
    print(f"  Output file: {result.get('output_file')}")
    print(f"  Status: {result.get('status')}")
