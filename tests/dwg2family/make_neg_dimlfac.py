import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010"); doc.units=4; doc.header["$DIMLFAC"]=-1.0   # negative = 'viewport scale' in paper space
m=doc.modelspace(); m.add_line((0,0),(100,0)); m.add_text("NEG",dxfattribs={"height":5}).set_placement((0,20))
doc.saveas(d+"/e-negdimlfac.dxf")
