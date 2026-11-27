import os, json, subprocess, re

fpath = r'C:\Users\PH\.gemini\antigravity\brain\a3dbe10e-3abb-42d2-ac0b-c94056e8e2ba\.user_uploaded\media_1791442230388.pdf'
ocr_script = os.path.join('backend', 'ocr_runner.ps1')
cmd = ['powershell', '-ExecutionPolicy', 'Bypass', '-File', ocr_script, '-InputPath', fpath, '-Rotation', '0']
proc = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='ignore')
blocks = json.loads(proc.stdout) if proc.returncode == 0 and proc.stdout.strip() else []

h_idx = -1
for i in range(min(30, len(blocks))):
    t_low = blocks[i]['text'].lower()
    if any(k in t_low for k in ['product', 'item description', 'unit price', 'qty', 'value', 'discl', 'disc1']):
        h_idx = max(h_idx, i)

f_idx = len(blocks)
for i in range(h_idx + 1, len(blocks)):
    t_low = blocks[i]['text'].lower()
    if any(kw in t_low for kw in ['camscanner', 'المسح الضوئي']):
        f_idx = min(f_idx, i)
        break

t_lines = blocks[h_idx + 1:f_idx]
with open('lines_out.txt', 'w', encoding='utf-8') as f:
    f.write(f"Header index: {h_idx}, Footer index: {f_idx}, Table lines count: {len(t_lines)}\n")
    for idx, l in enumerate(t_lines):
        fw = l['words'][0]['text'] if l['words'] else ''
        fw_x = l['words'][0]['x'] if l['words'] else 0
        has_date = bool(re.search(r'\b(20\d{2}[-/]\d{2}[-/]\d{2}|\d{2}[-/]\d{2}[-/]20\d{2})\b', l['text']))
        has_barcode = bool(re.search(r'\b000000\d{7}\b|\b019399\d{7}\b|\b10020\d{9}\b', l['text']))
        f.write(f"L{idx} (y={l['y']}): fw={fw!r} (x={fw_x}) | has_date={has_date} | has_bc={has_barcode} | text={l['text']}\n")
