"""Template-based OOXML slide editor. Does not need python-pptx."""
from copy import deepcopy
import posixpath as pos
from pathlib import Path
import re, struct, zipfile
try:
    from lxml import etree as X
    parse = lambda raw: X.fromstring(raw, X.XMLParser(resolve_entities=False, no_network=True))
except ImportError:
    import xml.etree.ElementTree as X
    parse = X.fromstring

NS = dict(p="http://schemas.openxmlformats.org/presentationml/2006/main",
          a="http://schemas.openxmlformats.org/drawingml/2006/main",
          r="http://schemas.openxmlformats.org/officeDocument/2006/relationships",
          rel="http://schemas.openxmlformats.org/package/2006/relationships",
          ct="http://schemas.openxmlformats.org/package/2006/content-types")
for k,v in NS.items():
    X.register_namespace(k,v)
P = "ppt/presentation.xml"
CT = "[Content_Types].xml"
TYPE = "application/vnd.openxmlformats-officedocument.presentationml."
U = 12700  # EMU per typographic point


def q(k):
    n,tag = k.split(":")
    return "{"+NS[n]+"}"+tag


def sub(parent, k, **attrs):
    node = X.Element(q(k), {a:str(v) for a,v in attrs.items() if v is not None})
    if parent is not None:
        parent.append(node)
    return node


def get(x, path):
    return x.find(path, NS) if x is not None else None


def val(node, attr, default=None):
    return node.get(attr, default) if node is not None else default


def xmltext(node):
    return "\n".join("".join(t.text or "" for t in para.iter(q("a:t"))) for para in node.iter(q("a:p"))).strip()


def sid(x):
    return int(val(get(x,"*/p:cNvPr"), "id", -1))


def ph(x):
    return get(x, "*/p:nvPr/p:ph")


def pi(x):
    return int(val(ph(x),"idx",0)) if ph(x) is not None else None


def role(x):
    return val(ph(x),"type","obj") if ph(x) is not None else None


def coords(x):
    tr = get(x,"p:spPr/a:xfrm")
    if tr is None:
        tr = get(x,"p:xfrm")
    off, ext = get(tr,"a:off"),get(tr,"a:ext")
    if off is not None and ext is not None:
        return [round(int(n.get(k))/U,2) for n,k in [(off,"x"),(off,"y"),(ext,"cx"),(ext,"cy")]]


def place(parent, b, frame=False):
    tr = sub(parent,"p:xfrm" if frame else "a:xfrm")
    x,y,w,h = [round(a*U) for a in b]
    sub(tr,"a:off",x=x,y=y)
    sub(tr,"a:ext",cx=w,cy=h)


def nonvisual(parent, kind, i, name, alt=None, slot=None):
    nv = sub(parent,"p:nv"+kind+"Pr")
    sub(nv,"p:cNvPr",id=i,name=name,descr=alt)
    sub(nv,"p:cNv"+kind+"Pr")
    v = sub(nv,"p:nvPr")
    if slot is not None:
        v.append(deepcopy(slot))


def tree(kind):
    root = sub(None,"p:"+kind)
    group = sub(sub(root,"p:cSld"),"p:spTree")
    nonvisual(group,"GrpSp",1,"")
    sub(group,"p:grpSpPr")
    sub(sub(root,"p:clrMapOvr"),"a:masterClrMapping")
    return root,group


def paint(n, color):
    fill = sub(n, "a:solidFill")
    if re.fullmatch("[a-fA-F0-9]{6}", color):
        sub(fill,"a:srgbClr",val=color)
    else:
        sub(fill,"a:schemeClr",val=color)


def textbody(t, text, item):
    old = get(t,"a:p/a:r/a:rPr")
    existing = get(t,"a:p/a:pPr")
    if get(t,"a:bodyPr") is None:
        sub(t,"a:bodyPr")
    if get(t,"a:lstStyle") is None:
        sub(t,"a:lstStyle")
    for child in t.findall("a:p",NS):
        t.remove(child)
    for line in str(text).split("\n"):
        para = sub(t,"a:p")
        if existing is not None and not item.get("plain"):
            para.append(deepcopy(existing))
        else:
            props = sub(para,"a:pPr",algn=item.get("align"),marL=0,indent=0)
            if item.get("gap") is not None:
                sub(sub(props,"a:spcAft"),"a:spcPts",val=int(item["gap"]*100))
            sub(props,"a:buNone")
        run = sub(para,"a:r")
        if old is not None and not any(k in item for k in ("font","color","plain")):
            style = deepcopy(old)
            for tag in ["a:hlinkClick","a:hlinkMouseOver"]:
                for h in style.findall(tag, NS):
                    style.remove(h)
            run.append(style)
        else:
            style = sub(run,"a:rPr")
        if "pt" in item:
            style.set("sz",str(round(100*item["pt"])))
        if "bold" in item:
            style.set("b",str(int(item["bold"])))
        if item.get("color"):
            paint(style,item["color"])
        if item.get("font"):
            for tag in ("latin","ea","cs"):
                sub(style,"a:"+tag,typeface=item["font"])
        sub(run,"a:t").text = line


def make_shape(g, i, item, slot=None):
    s = sub(g,"p:sp")
    nonvisual(s,"Sp",i,item.get("name",f"Text {i}"),slot=slot)
    props = sub(s,"p:spPr")
    if "box" in item:
        place(props,item["box"])
    t = sub(s,"p:txBody")
    body = sub(t,"a:bodyPr",wrap="square")
    if slot is None:
        for k in ("lIns","tIns","rIns","bIns"):
            body.set(k,"0")
        sub(body,"a:noAutofit")
    textbody(t,item["text"],item)
    return s


def table(g, i, item, box, slot):
    rows = item["rows"]
    cols = len(rows[0])
    if not cols or any(len(r)!=cols for r in rows):
        raise ValueError("rectangular rows required")
    shape = sub(g,"p:graphicFrame")
    nonvisual(shape,"GraphicFrame",i,item.get("name",f"Table {i}"),slot=slot)
    place(shape,box,True)
    tx = sub(sub(sub(shape,"a:graphic"),"a:graphicData",uri=NS["a"].rsplit("/",1)[0]+"/table"),"a:tbl")
    sub(tx,"a:tblPr",firstRow=1,bandRow=1)
    grid = sub(tx,"a:tblGrid")
    widths = item.get("weights",[1]*cols)
    if len(widths)!=cols or min(widths)<=0:
        raise ValueError("one positive weight per column")
    for w in widths:
        sub(grid,"a:gridCol",w=round(U*box[2]*w/sum(widths)))
    for j,row in enumerate(rows):
        tr = sub(tx,"a:tr",h=round(U*box[3]/len(rows)))
        for v in row:
            cell = sub(tr,"a:tc")
            textbody(sub(cell,"a:txBody"),v,dict(pt=item.get("pt",17),font=item.get("font"),
                     color="lt1" if not j else "dk1",bold=not j))
            paint(sub(cell,"a:tcPr",anchor="ctr"),"accent1" if not j else ("lt1" if j%2 else "lt2"))
    return shape


def relfile(p):
    return pos.join(pos.dirname(p),"_rels",pos.basename(p)+".rels")


class Deck:
    def __init__(self, path):
        with zipfile.ZipFile(path) as z:
            self.files = {p:z.read(p) for p in z.namelist()}
        self.changed = {}
        self.pres = self.edit(P)
        size = get(self.pres,"p:sldSz")
        self.size = [round(int(size.get(k))/U,2) for k in ("cx","cy")]
        self.ids = get(self.pres,"p:sldIdLst")
        if self.ids is None:
            self.ids = sub(None,"p:sldIdLst")
            self.pres.insert(list(self.pres).index(size), self.ids)
        self.original = [(x,self.target(P,x.get(q("r:id")))) for x in self.ids]
        self.layouts = sorted([p for p in self.files if re.fullmatch(r"ppt/slideLayouts/slideLayout\d+.xml",p)],
                              key=lambda p:int(re.search(r"\d+",p)[0]))
        self.nextid = 1 + max([255]+[int(x.get("id")) for x,_ in self.original])
        self.used = []
        self.warnings = []

    def read(self,p):
        return self.changed[p] if p in self.changed else parse(self.files[p])

    def edit(self,p):
        if p not in self.changed:
            self.changed[p] = self.read(p)
        return self.changed[p]

    def target(self,p,rid=None,kind=None):
        if relfile(p) not in self.files and relfile(p) not in self.changed:
            return None
        for rel in self.read(relfile(p)):
            if (rid and rel.get("Id")==rid) or (kind and rel.get("Type").endswith("/"+kind)):
                return pos.normpath(pos.join(pos.dirname(p),rel.get("Target"))).lstrip("/")

    def link(self,p,target,kind):
        r = relfile(p)
        if r not in self.files and r not in self.changed:
            self.changed[r] = sub(None,"rel:Relationships")
        root = self.edit(r)
        ids = {x.get("Id") for x in root}
        rid = next("rId"+str(i) for i in range(1,len(ids)+2) if "rId"+str(i) not in ids)
        sub(root,"rel:Relationship",Id=rid,Type=NS["r"]+"/"+kind,Target=pos.relpath(target,pos.dirname(p)))
        return rid

    def addpart(self,kind,root):
        idx = 1
        while True:
            p = f"ppt/{kind}s/{kind}{idx}.xml"
            if p not in self.files and p not in self.changed:
                break
            idx += 1
        self.changed[p] = root
        sub(self.edit(CT),"ct:Override",PartName="/"+p,ContentType=TYPE+kind+"+xml")
        return p

    def box(self,x,layout):
        direct = coords(x)
        if direct or pi(x) is None:
            return direct
        slot = next((s for s in get(self.read(layout),"p:cSld/p:spTree") if pi(s)==pi(x)),x)
        if coords(slot):
            return coords(slot)
        master = self.target(layout,kind="slideMaster")
        family = {"ctrTitle":"title","obj":"body","subTitle":"body","pic":"body"}.get(role(slot),role(slot))
        return next((coords(m) for m in get(self.read(master),"p:cSld/p:spTree") if role(m)==family),None)

    def inventory(self):
        def info(p,layout):
            root = self.read(p)
            return dict(part=p,layout=pos.basename(layout),name=get(root,"p:cSld").get("name"),
                      shapes=[dict(id=sid(s),name=val(get(s,"*/p:cNvPr"),"name"),slot=pi(s),role=role(s),
                      box=self.box(s,layout),kind=s.tag.split("}")[-1],text=xmltext(s)[:300])
                      for s in get(root,"p:cSld/p:spTree") if sid(s)>=0])
        return dict(points=self.size,layouts=[info(p,p) for p in self.layouts],
                    slides=[info(p,self.target(p,kind="slideLayout")) for _,p in self.original],
                    theme_fonts=sorted(set(v.get("typeface") for p in self.files if re.match(r"ppt/theme/theme\d+.xml",p)
                                       for v in self.read(p).iter() if v.get("typeface"))))

    def notes(self,p,text):
        path = self.target(p,kind="notesSlide")
        if not path:
            master = self.target(P,kind="notesMaster")
            if not master:
                m,g = tree("notesMaster")
                m.remove(get(m,"p:clrMapOvr"))
                sub(m,"p:clrMap",bg1="lt1",tx1="dk1",bg2="lt2",tx2="dk2",hlink="hlink",folHlink="folHlink",
                    **{"accent"+str(i):"accent"+str(i) for i in range(1,7)})
                master = self.addpart("notesMaster",m)
                theme = next((v for v in self.files if re.match("ppt/theme/theme[0-9]+.xml",v)),None)
                if theme:
                    # PowerPoint needs a distinct theme part for the notes master.
                    n = 1
                    while f"ppt/theme/theme{n}.xml" in self.files:
                        n += 1
                    clone = f"ppt/theme/theme{n}.xml"
                    self.files[clone] = self.files[theme]
                    if relfile(theme) in self.files:
                        self.files[relfile(clone)] = self.files[relfile(theme)]
                    sub(self.edit(CT),"ct:Override",PartName="/"+clone,
                        ContentType="application/vnd.openxmlformats-officedocument.theme+xml")
                    self.link(master,clone,"theme")
                ml = sub(None,"p:notesMasterIdLst")
                self.pres.insert(1 if get(self.pres,"p:sldMasterIdLst") is not None else 0,ml)
                sub(ml,"p:notesMasterId").set(q("r:id"),self.link(P,master,"notesMaster"))
                ns = get(self.pres,"p:notesSz")
                w,h = [int(ns.get(k))/U for k in ("cx","cy")] if ns is not None else [540,720]
                for i,(typ,y) in enumerate([("sldImg",.055),("body",.51)],2):
                    make_shape(g,i,dict(text="",box=[.09*w,y*h,.82*w,.4*h]),sub(None,"p:ph",type=typ,idx=i-2))
            root,g = tree("notes")
            path = self.addpart("notesSlide",root)
            self.link(p,path,"notesSlide")
            self.link(path,master,"notesMaster")
            self.link(path,p,"slide")
            for i,s in enumerate(get(self.read(master),"p:cSld/p:spTree"),2):
                if role(s) in ("sldImg","body","sldNum"):
                    make_shape(g,i,dict(text=""),ph(s))
        g = get(self.edit(path),"p:cSld/p:spTree")
        body = next((s for s in g if role(s)=="body"),None)
        if body is None:
            body = make_shape(g,max(sid(s) for s in g)+1,dict(text=""),sub(None,"p:ph",type="body",idx=1))
        t = get(body,"p:txBody")
        textbody(t if t is not None else sub(body,"p:txBody"),text,{"plain":True,"pt":12})

    def picture(self,g,p,i,item,box,slot):
        data = Path(item["image"]).read_bytes()
        if not data.startswith(b"\x89PNG\r\n\x1a\n"):
            raise ValueError("use PNG input")
        w,h = struct.unpack(">II",data[16:24])
        a,b,c,d = box
        scale = min(c/w,d/h)
        rect = [a+(c-w*scale)/2,b+(d-h*scale)/2,w*scale,h*scale]
        path = f"ppt/media/evidence{len(self.files)}.png"
        while path in self.files:
            path = path[:-4]+"x.png"
        self.files[path] = data
        sub(self.edit(CT),"ct:Override",PartName="/"+path,ContentType="image/png")
        s = sub(g,"p:pic")
        nonvisual(s,"Pic",i,item.get("name",f"Evidence {i}"),item["alt"],slot)
        fill = sub(s,"p:blipFill")
        sub(fill,"a:blip").set(q("r:embed"),self.link(p,path,"image"))
        sub(sub(fill,"a:stretch"),"a:fillRect")
        props = sub(s,"p:spPr")
        place(props,rect)
        sub(sub(props,"a:prstGeom",prst="rect"),"a:avLst")
        return s

    def slide(self,spec,notes):
        page = len(self.used)+1
        if "reuse" in spec:
            if not 1 <= spec["reuse"] <= len(self.original):
                raise ValueError("unknown starting slide")
            node,p = self.original[spec["reuse"]-1]
            if node in self.used:
                raise ValueError("each starting slide may be reused once")
            root = self.edit(p)
            g = get(root,"p:cSld/p:spTree")
            layout = self.target(p,kind="slideLayout")
        else:
            layout = "ppt/slideLayouts/slideLayout"+str(spec["layout"])+".xml"
            if layout not in self.layouts:
                raise ValueError("unknown layout "+layout)
            root,g = tree("sld")
            p = self.addpart("slide",root)
            self.link(p,layout,"slideLayout")
            node = sub(None,"p:sldId",id=self.nextid)
            self.nextid += 1
            node.set(q("r:id"),self.link(P,p,"slide"))
        self.used.append(node)
        layout_tree = get(self.read(layout),"p:cSld/p:spTree")
        slots = {pi(s):s for s in layout_tree if pi(s) is not None}
        seq = max([1]+[int(v.get("id")) for v in g.iter(q("p:cNvPr"))])+1
        edits = []
        for item in spec.get("items",[]):
            slot = item.get("slot")
            if slot is not None and slot not in slots:
                raise ValueError(f"page {page}: layout lacks slot {slot}")
            old = next((s for s in g if (sid(s)==item["id"] if "id" in item else
                       slot is not None and pi(s)==slot)),None)
            if old is None and "id" in item:
                raise ValueError(f"page {page}: no shape {item['id']}")
            i = sid(old) if old is not None else seq
            if old is None:
                seq += 1
            anchor = ph(old) if old is not None else ph(slots.get(slot))
            before = xmltext(old) if old is not None else None
            if item.get("delete"):
                if old is None:
                    raise ValueError("delete needs a real shape")
                g.remove(old)
                edits.append(dict(id=i,removed=before))
                continue
            b = item.get("box") or self.box(old if old is not None else slots.get(slot),layout)
            if not b or min(b[2:])<=0:
                raise ValueError(f"page {page}: add explicit box to shape {i}")
            if min(b[:2]) < -0.5 or any(b[k]+b[k+2]>self.size[k]+0.5 for k in [0,1]):
                self.warnings.append(f"p{page} shape {i} off slide")
            if "text" in item and old is not None:
                t = get(old,"p:txBody")
                if t is None:
                    raise ValueError(f"p{page} shape {i} not an editable text shape")
                textbody(t,item["text"],item)
                if "box" in item:
                    props = get(old,"p:spPr")
                    prev = get(props,"a:xfrm")
                    if prev is not None:
                        props.remove(prev)
                    place(props,b)
                    tr = props[-1]
                    props.remove(tr)
                    props.insert(0,tr)
                s = old
            else:
                if old is not None:
                    g.remove(old)
                if "rows" in item:
                    s = table(g,i,item,b,anchor)
                elif "image" in item:
                    s = self.picture(g,p,i,item,b,anchor)
                else:
                    s = make_shape(g,i,item,anchor)
            edits.append(dict(id=i,slot=pi(s),box=b,previous=before,now=xmltext(s) or item.get("alt"),
                              pt=item.get("pt"),font=item.get("font"),kind=s.tag.split("}")[-1]))
        self.notes(p,notes)
        return dict(part=p,layout=layout,edits=edits,visible=[dict(id=sid(s),text=xmltext(s),
                    box=self.box(s,layout),slot=pi(s)) for s in g if sid(s)>=0])

    def save(self,path):
        self.ids[:] = self.used
        removed = {x.get(q("r:id")):p for x,p in self.original if x not in self.used}
        rels = self.edit(relfile(P))
        for r in list(rels):
            if r.get("Id") in removed:
                rels.remove(r)
        # Keep other relationships intact. Discard unreferenced old slides and their notes.
        removed_parts = set(removed.values())
        removed_parts.update(self.target(p,kind="notesSlide") for p in list(removed_parts))
        removed_parts.discard(None)
        for p in list(self.files):
            if not p.endswith(".rels") or p in self.changed or p in [relfile(k) for k in removed_parts]:
                continue
            for link in self.read(p):
                if link.get("TargetMode")=="External":
                    continue
                target = pos.normpath(pos.join(pos.dirname(pos.dirname(p)),link.get("Target"))).lstrip("/")
                if target in removed_parts:
                    raise ValueError("retained internal link to omitted slide: "+p)
        for p in removed_parts:
            self.files.pop(p,None)
            self.files.pop(relfile(p),None)
        ct = self.edit(CT)
        for child in list(ct):
            if child.get("PartName","").lstrip("/") in removed_parts:
                ct.remove(child)
            if child.get("PartName")=="/"+P:
                child.set("ContentType",TYPE+"presentation.main+xml")
        for p,root in self.changed.items():
            self.files[p] = X.tostring(root, encoding="UTF-8", xml_declaration=True)
        with zipfile.ZipFile(path,"w",compression=zipfile.ZIP_DEFLATED) as z:
            for p,data in self.files.items():
                z.writestr(p,data)
