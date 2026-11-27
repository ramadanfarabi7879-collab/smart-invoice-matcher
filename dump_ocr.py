import os, subprocess, json

fpath = r'C:\Users\PH\.gemini\antigravity\brain\a3dbe10e-3abb-42d2-ac0b-c94056e8e2ba\.user_uploaded\media_1791442230388.pdf'
ocr_script = os.path.join('backend', 'ocr_runner.ps1')
cmd = ['powershell', '-ExecutionPolicy', 'Bypass', '-File', ocr_script, '-InputPath', fpath, '-Rotation', '0']
proc = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='ignore')
blocks = json.loads(proc.stdout) if proc.returncode == 0 and proc.stdout.strip() else []

with open('ocr_analysis.txt', 'w', encoding='utf-8') as f:
    f.write(f'Total lines: {len(blocks)}\n')
    for i, b in enumerate(blocks):
        y_val = b.get('y')
        text_val = b.get('text')
        f.write(f'Line {i+1} (y={y_val}): {text_val}\n')
