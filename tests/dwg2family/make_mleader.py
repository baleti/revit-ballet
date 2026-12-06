import ezdxf, sys
import ezdxf.render
d=sys.argv[1]
doc=ezdxf.new("R2018", setup=True); doc.units=4; doc.header["$DIMLFAC"]=1.0
for ds in doc.dimstyles: ds.dxf.dimlfac=1.0
m=doc.modelspace()
ml=m.add_multileader_mtext("Standard")
ml.set_content("Detail note A",char_height=5)
ml.add_leader_line(ezdxf.render.ConnectionSide.left,[ezdxf.math.Vec2(100,100)])
ml.build(insert=ezdxf.math.Vec2(200,150))
doc.saveas(d+"/e-mleader.dxf")
