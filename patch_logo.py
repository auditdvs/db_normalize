"""
Pindahkan logo dari app.py LAMA ke app.py BARU secara otomatis.

Pakai:   python patch_logo.py app_lama.py app.py
"""
import re
import sys

if len(sys.argv) != 3:
    sys.exit("Pakai: python patch_logo.py <app_lama.py> <app_baru.py>")

old_path, new_path = sys.argv[1], sys.argv[2]
old = open(old_path, encoding="utf-8").read()
new = open(new_path, encoding="utf-8").read()

m = re.search(r'^LOGO_B64\s*=\s*\(\n(?:[ \t]*"[^"\n]*"[ \t]*\n)+\)', old, flags=re.M)
if not m:
    sys.exit("LOGO_B64 tidak ditemukan di file lama.")

line = re.search(r'^LOGO_B64\s*=\s*""[^\n]*$', new, flags=re.M)
if not line:
    sys.exit("Baris 'LOGO_B64 = \"\"' tidak ditemukan di file baru (mungkin sudah terisi).")

new = new[: line.start()] + m.group(0) + new[line.end():]
open(new_path, "w", encoding="utf-8").write(new)
print(f"OK: logo ({len(m.group(0)):,} karakter) dipasang ke {new_path}")
