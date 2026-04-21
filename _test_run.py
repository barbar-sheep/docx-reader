"""Helper: run skill.py using --path-hex (hex-encoded GBK bytes)."""
import os
import subprocess

SKILL = u'D:\\project\\docx_reader\\skill.py'
uwb_dir = u'F:\\UWB'

docx_path = None
for name in os.listdir(uwb_dir):
    full = os.path.join(uwb_dir, name)
    if os.path.isfile(full) and not name.startswith('~') and full.lower().endswith('.docx'):
        docx_path = full
        break

if not docx_path:
    print("No docx found")
    raise SystemExit(1)

print("Found (GBK repr):", repr(docx_path))

# Encode as GBK bytes, then hex-encode
path_hex = docx_path.encode('gbk').hex()
print("path_hex:", path_hex)

r = subprocess.run(
    ['python', SKILL, '--path-hex', path_hex],
    capture_output=True,
    encoding='gbk',
    errors='replace'
)
print(r.stdout[:6000])
if r.stderr:
    print("STDERR:", r.stderr[:500])
