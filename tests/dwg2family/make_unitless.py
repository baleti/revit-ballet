import ezdxf, sys
doc = ezdxf.new("R2010"); doc.units = 0; doc.header["$DIMLFAC"] = 1; m = doc.modelspace()
m.add_line((0, 0), (100, 0)); m.add_text("U", dxfattribs={"height": 5, "insert": (100, 0)})
doc.saveas(sys.argv[1] + "/e-unitless.dxf")
