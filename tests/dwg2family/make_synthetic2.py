#!/usr/bin/env python3
"""Second synthetic DXF: blocks (nested + rotated), bulge polyline, hatch with a hole, dashed linetype, elevated entities.
Usage: make_synthetic2.py out.dxf"""
import sys, math, ezdxf
doc = ezdxf.new("R2010", setup=True); doc.units = 4
# ezdxf setup=True writes DIMLFAC=100, which Revit's import applies to ALL geometry (x100); neutralise it
doc.header["$DIMLFAC"] = 1.0
for ds in doc.dimstyles: ds.dxf.dimlfac = 1.0
msp = doc.modelspace()
for n in ("L-OUT", "L-IN", "L-DASH", "L-HATCH"): doc.layers.add(n, linetype=("DASHED" if n == "L-DASH" else "Continuous"))
b = doc.blocks.new("BOX"); b.add_lwpolyline([(0, 0), (20, 0), (20, 10), (0, 10)], close=True, dxfattribs={"layer": "L-IN"})
b2 = doc.blocks.new("PAIR"); b2.add_blockref("BOX", (0, 0)); b2.add_blockref("BOX", (30, 0), dxfattribs={"rotation": 90})
msp.add_blockref("PAIR", (100, 100), dxfattribs={"layer": "L-OUT", "rotation": 30, "xscale": 2, "yscale": 2})
msp.add_lwpolyline([(0, 0, 0, 0, 0), (50, 0, 0, 0, 0.5), (50, 50, 0, 0, 0), (0, 50, 0, 0, -0.3)], format="xyseb", close=True, dxfattribs={"layer": "L-OUT"})
msp.add_line((0, 80), (100, 80), dxfattribs={"layer": "L-DASH", "linetype": "DASHED"})
msp.add_line((0, 0, 25), (30, 30, 25), dxfattribs={"layer": "L-DASH"})  # elevated, must be flattened
h = msp.add_hatch(color=2, dxfattribs={"layer": "L-HATCH", "color": 2}); h.set_solid_fill(color=2)
h.paths.add_polyline_path([(200, 0), (300, 0), (300, 100), (200, 100)], is_closed=True)
h.paths.add_polyline_path([(230, 30), (270, 30), (270, 70), (230, 70)], is_closed=True)  # hole
msp.add_text("Z1", dxfattribs={"layer": "L-OUT", "height": 5}).set_placement((0, -20))
msp.add_mtext("two\\Plines", dxfattribs={"layer": "L-OUT", "char_height": 5, "insert": (60, -20), "rotation": 30})
doc.saveas(sys.argv[1])
