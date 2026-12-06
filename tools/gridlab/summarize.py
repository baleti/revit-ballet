#!/usr/bin/env python3
"""Turns results/*.json into markdown tables (one per framework / row count / column count)."""
import glob, json, os, re, collections
runs = collections.defaultdict(dict)
for f in sorted(glob.glob(os.path.join(os.path.dirname(__file__), 'results', '*.json'))):
    m = re.match(r'(.+?)-(winforms-dgv|winforms-custom|wpf-custom|webview2|skia|avalonia)-(\d+)(?:-(\d+))?\.json$', os.path.basename(f))
    if not m: continue
    tfm, be, rows, cols = m.group(1), m.group(2), int(m.group(3)), int(m.group(4) or 20)
    runs[(tfm, rows, cols)][be] = json.load(open(f))
print('| framework | rows x cols | backend | cold open | warm open | filter paint p50 | scroll p95 | select all | mem after open | external | after close |')
print('|---|---|---|---|---|---|---|---|---|---|---|')
for (tfm, rows, cols), d in sorted(runs.items()):
    for be, j in d.items():
        if 'Error' in j: print(f'| {tfm} | {rows} x {cols} | {be} | ERROR | | | | | | | |'); continue
        paints = sorted(x['paintMs'] for x in j['Filters'] if x['rows'] > 0)
        p50 = paints[len(paints) // 2] if paints else 0
        print(f"| {tfm} | {rows} x {cols} | {be} | {j['ColdOpenMs']:.0f} ms | {j['WarmOpenMs']:.0f} ms | {p50:.0f} ms | {j['ScrollP95Ms']:.1f} ms | {j['SelectAllMs']:.0f} ms | {j['MemAfterOpenMB']-j['MemBaselineMB']:+.0f} MB | {j['ExternalMB']:.0f} MB | {j['MemAfterCloseMB']-j['MemBaselineMB']:+.0f} MB |")
