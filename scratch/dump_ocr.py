import subprocess, json, sys, os
sys.stdout.reconfigure(encoding='utf-8')

ocr_script = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'backend', 'ocr_runner.ps1')
cmd = [
    "powershell",
    "-ExecutionPolicy", "Bypass",
    "-File", ocr_script,
    "-InputPath", "data/last_uploaded_invoice.pdf",
    "-Rotation", "0"
]

proc = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='ignore')
blocks = json.loads(proc.stdout)
print(f"Total blocks returned by OCR: {len(blocks)}")
for i, b in enumerate(blocks):
    print(f"Block #{i+1} [y={b.get('y')}, x={b.get('x')}]: {b.get('text')}")
