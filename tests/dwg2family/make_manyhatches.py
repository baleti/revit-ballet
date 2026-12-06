import ezdxf, sys
n = int(sys.argv[2])
doc = ezdxf.new("R2010"); doc.units = 4; doc.header["$DIMLFAC"] = 1; m = doc.modelspace()
for i in range(n):
    x = (i % 100) * 12; y = (i // 100) * 12
    h = m.add_hatch(color=(i % 250) + 1)
    h.set_solid_fill(color=(i % 250) + 1)
    h.paths.add_polyline_path([(x, y), (x + 10, y), (x + 10, y + 10), (x, y + 10)], is_closed=True)
doc.saveas("%s/e-hatches%d.dxf" % (sys.argv[1], n))
