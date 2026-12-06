import ezdxf, sys
doc = ezdxf.new("R2010"); doc.units = 4; doc.header["$DIMLFAC"] = 1; m = doc.modelspace()
m.add_line((0, 0, 0), (100, 0, 0)); m.add_line((100, 0, 0), (100, 50, 0))            # flat, kept
m.add_line((0, 0, 0), (0, 0, 80))                                                     # vertical line (pure Z)
m.add_line((10, 10, 5), (60, 40, 25))                                                 # sloped 3D line
m.add_polyline3d([(0, 60, 0), (30, 60, 10), (60, 70, 20)])                           # 3D polyline
m.add_line((200, 0, 30), (260, 0, 30))                                                # flat but at elevation 30
c = m.add_circle((300, 0, 0), 20, dxfattribs={"extrusion": (0, 1, 0)})               # circle in a vertical plane
doc.saveas(sys.argv[1] + "/e-3d.dxf")
