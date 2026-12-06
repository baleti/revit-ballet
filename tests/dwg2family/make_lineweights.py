import ezdxf, sys
d=sys.argv[1]
doc=ezdxf.new("R2010"); doc.units=4; m=doc.modelspace()
lws=[0,5,9,13,15,18,20,25,30,35,40,50,53,60,70,80,90,100,106,120,140,158,200,211]
for i,lw in enumerate(lws):
    n=f"LW{lw:03d}"; doc.layers.add(n,lineweight=lw)
    m.add_line((0,i*10),(100,i*10),dxfattribs={"layer":n})
doc.saveas(d+"/e-lw.dxf")
