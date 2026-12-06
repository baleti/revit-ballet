import ezdxf, sys
doc = ezdxf.new("R2010"); doc.units = 4; doc.header["$DIMLFAC"] = 1; m = doc.modelspace()
m.add_line((0, 0), (100, 0)); m.add_line((100, 0), (100, 50)); m.add_text("BIN", dxfattribs={"height": 5, "insert": (10, 10)})
doc.saveas(sys.argv[1] + "/e-binary.dxf", fmt="bin")
