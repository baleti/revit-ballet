#!/usr/bin/env python3
"""Synthetic DWG for the DWG-to-detail-family test (own data, no private material).
Usage: make_synthetic.py out.dwg   (needs ezdxf; writes DXF to out.dxf as well, DWG via odafc if available, else DXF only)"""
import sys, ezdxf
from ezdxf.enums import TextEntityAlignment
doc = ezdxf.new("R2010", setup=True)
doc.units = 4  # mm
# ezdxf setup=True writes DIMLFAC=100, which Revit's import applies to ALL geometry (x100); neutralise it
doc.header["$DIMLFAC"] = 1.0
for ds in doc.dimstyles: ds.dxf.dimlfac = 1.0
msp = doc.modelspace()
for name, color in (("A-WALL", 1), ("A-DETL", 3), ("A-HATCH", 5), ("A-TEXT", 7), ("A-CENT", 2)):
    doc.layers.add(name, color=color, lineweight=(70 if name == "A-WALL" else 13))
msp.add_lwpolyline([(0, 0), (200, 0), (200, 60), (150, 60), (150, 20), (0, 20)], close=True, dxfattribs={"layer": "A-WALL"})
msp.add_line((0, 100), (200, 100), dxfattribs={"layer": "A-DETL"})
msp.add_line((0, 0.001), (0.0005, 0.001), dxfattribs={"layer": "A-DETL"})  # sub-tolerance line, must be skipped
msp.add_circle((100, 40), 10, dxfattribs={"layer": "A-DETL"})
msp.add_arc((50, 100), 30, 0, 180, dxfattribs={"layer": "A-DETL"})
msp.add_spline([(0, 150), (50, 180), (100, 120), (150, 170)], dxfattribs={"layer": "A-CENT"})
h = msp.add_hatch(color=5, dxfattribs={"layer": "A-HATCH", "color": 5})
h.set_solid_fill(color=5)
h.paths.add_polyline_path([(220, 0), (260, 0), (260, 40), (220, 40)], is_closed=True)
msp.add_text("SKY", dxfattribs={"layer": "A-TEXT", "height": 8}).set_placement((0, 200))
out = sys.argv[1]
doc.saveas(out.rsplit(".", 1)[0] + ".dxf")
try:
    from ezdxf.addons import odafc
    odafc.convert(out.rsplit(".", 1)[0] + ".dxf", out, version="R2013", replace=True)
except Exception as e:
    print("DWG conversion unavailable (", e, "), DXF only", file=sys.stderr)
