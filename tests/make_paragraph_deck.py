import os, sys, time, subprocess, tempfile, uno
from com.sun.star.beans import PropertyValue
from com.sun.star.awt import Point, Size
def pv(n,v):
    p=PropertyValue(); p.Name=n; p.Value=v; return p
prof=tempfile.mkdtemp(); port=2331
proc=subprocess.Popen([os.environ.get("SOFFICE", "soffice"),f"-env:UserInstallation=file://{prof}","--headless","--invisible","--norestore",f"--accept=socket,host=127.0.0.1,port={port};urp;"],stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
local=uno.getComponentContext(); res=local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver",local)
for _ in range(60):
    try: ctx=res.resolve(f"uno:socket,host=127.0.0.1,port={port};urp;StarOffice.ComponentContext"); break
    except Exception: time.sleep(0.5)
d=ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop",ctx)
doc=d.loadComponentFromURL("private:factory/simpress","_blank",0,(pv("Hidden",True),))
pg=doc.DrawPages.getByIndex(0); pg.Layout=20
cases=[("sp_only",{"ParaTopMargin":400,"ParaBottomMargin":300}),("left_indent",{"ParaLeftMargin":1000}),
       ("first_indent",{"ParaFirstLineIndent":800}),("right_margin",{"ParaRightMargin":1500}),
       ("sp_center",{"ParaTopMargin":400,"ParaAdjust":uno.Enum("com.sun.star.style.ParagraphAdjust","CENTER")}),
       ("tabs",{"ParaTabStops":()}),]
for i,(nm,props) in enumerate(cases):
    s=doc.createInstance("com.sun.star.drawing.TextShape"); pg.add(s)
    s.Position=Point(500+(i%3)*9000, 500+(i//3)*7000); s.Size=Size(8500,6000); s.TextAutoGrowHeight=False; s.Name=nm
    s.setString("Alpha paragraph text that wraps around the box\nBeta paragraph\nGamma")
    c=s.Text.createTextCursor(); c.gotoStart(False); c.gotoEnd(True); c.CharHeight=18
    for k,v in props.items():
        if k!="ParaTabStops": c.setPropertyValue(k,v)
doc.storeToURL("file:///tmp/paratest.odp",(pv("FilterName","impress8"),))
doc.storeToURL("file:///tmp/paratest.pptx",(pv("FilterName","Impress MS PowerPoint 2007 XML"),))
doc.close(True)
try: d.terminate()
except Exception: pass
proc.wait(timeout=30)
