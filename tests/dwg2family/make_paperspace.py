import ezdxf, sys
doc = ezdxf.new("R2010"); doc.units = 4; doc.header["$DIMLFAC"] = 1
m = doc.modelspace(); m.add_line((0, 0), (100, 0)); m.add_line((100, 0), (100, 50))
ps = doc.layout("Layout1")
ps.add_line((0, 0), (10, 10)); ps.add_text("SHEET", dxfattribs={"height": 5, "insert": (5, 5)}); ps.add_circle((20, 20), 3)
doc.saveas(sys.argv[1] + "/e-paperspace.dxf")
