from pathlib import Path
import zipfile, hashlib, email, email.policy, json, sys
p = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).with_name("demo-export.zip")
with zipfile.ZipFile(p) as z:
    assert z.testzip() is None
    for line in z.read("SHA256SUMS.txt").decode().splitlines():
        h, path = line.split("  ", 1)
        assert hashlib.sha256(z.read(path)).hexdigest() == h
    m = json.loads(z.read("manifest.json"))
    assert m["messages"] == 2
    assert m["appVersion"] == "0.1.7" and m["schemaVersion"] == "1.0"
    for r in m["records"]:
        for a in r["attachments"]:
            assert a["exportedBytes"] == len(z.read(a["path"]))
            assert a["sha256"] == hashlib.sha256(z.read(a["path"])).hexdigest()
    for r in m["records"]:
        msg = email.message_from_bytes(z.read(r["eml"]), policy=email.policy.default)
        assert msg["Subject"]
        if r["id"] == "M0001":
            attachment = list(msg.iter_attachments())[0]
            assert attachment.get_payload(decode=True) == z.read(r["attachments"][0]["path"])
print("Independent ZIP, SHA-256, EML and attachment consistency verification: PASS")
