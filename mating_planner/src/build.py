"""Build ../index.html from page.html + engine.js + a data file.

Usage: python3 build.py [DATA.json] [OUTPUT.html]
Default: the simulated example. Do not commit a page built from real data.
"""
import sys
from pathlib import Path

d = Path(__file__).resolve().parent
data = Path(sys.argv[1]) if len(sys.argv) > 1 else d / 'example_data.json'
out = Path(sys.argv[2]) if len(sys.argv) > 2 else d.parent / 'index.html'
if len(sys.argv) == 2:
    sys.exit('Give an OUTPUT.html too, so that real data does not replace the example page')

s = (d / 'page.html').read_text(encoding='utf-8')
s = s.replace('/*ENGINE*/', (d / 'engine.js').read_text(encoding='utf-8'))
s = s.replace('/*DATA*/', data.read_text(encoding='utf-8'))
out.write_text(s, encoding='utf-8')
