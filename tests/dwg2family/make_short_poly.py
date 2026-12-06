import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
m.add_lwpolyline([(0,0),(100,0),(100.5,0),(100.5,50),(200,50)])      # a 0.5 mm segment (about 0.0016 ft): shorter than Revit's 0.0026 ft tolerance, longer than 1e-4
m.add_line((0,100),(100,100))
doc.saveas(d+"/e-shortpoly.dxf")
