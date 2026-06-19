import sys, os

src = os.path.expanduser(r"~\.codex\skills\github-push-china\SKILL.md")

with open(src, "rb") as f:
    data = f.read()

# Scan: keep ASCII as-is, decode GBK runs and re-encode to UTF-8
result = bytearray()
i = 0
while i < len(data):
    if data[i] >= 0x80:
        start = i
        while i < len(data) and data[i] >= 0x80:
            i += 1
        seq = data[start:i]
        # If even-length, try GBK decode
        if len(seq) % 2 == 0:
            try:
                text = seq.decode("gbk")
                result.extend(text.encode("utf-8"))
                continue
            except:
                pass
        # Fallback
        result.extend(seq)
    else:
        result.append(data[i])
        i += 1

out = r"X:\Commodity_MID_\skill_fixed.md"
with open(out, "wb") as f:
    f.write(result)

print(f"Fixed file written to {out}")
print(f"Original: {len(data)} bytes -> Fixed: {len(result)} bytes")

# Verify UTF-8
with open(out, "rb") as f:
    f.read().decode("utf-8")
print("UTF-8 verification: OK")

# Show diff
with open(src, "r", encoding="utf-8", errors="replace") as f:
    old = f.read()
with open(out, "r", encoding="utf-8") as f:
    new = f.read()

import difflib
for line in difflib.unified_diff(old.splitlines(), new.splitlines(), n=2):
    print(line)
