import ezdxf, sys
doc = ezdxf.new("R2010"); doc.units = 4; doc.header["$DIMLFAC"] = 1; m = doc.modelspace()
m.add_line((0, 0), (100, 0)); m.add_line((100, 0), (100, 50))
doc.add_xref_def("C:\\does\\not\\exist\\other-sheet.dwg", "OTHER")
m.add_blockref("OTHER", (200, 0))
doc.saveas(sys.argv[1] + "/e-xref.dxf")
