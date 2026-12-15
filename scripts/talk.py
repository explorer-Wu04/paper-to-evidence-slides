"""Inspect a real template, build the talk and check the exported document."""
import argparse, json, math, re, shutil, tempfile, platform, time, zipfile
from pathlib import Path
from itertools import combinations
from sources import check, norm, dump, run, pages, sha
from deck import Deck, get, xmltext, role, q, parse
import posixpath
from urllib.parse import unquote


def load(p):
    return json.loads(Path(p).read_text(encoding="utf-8-sig"))


def required(contract):
    if isinstance(contract,list):
        return [v if isinstance(v,str) else v.get("name",v.get("field")) for v in contract if isinstance(v,(str,dict))]
    if not isinstance(contract,dict):
        return []
    if isinstance(contract.get("properties"),dict):
        return list(contract["properties"])
    for k in ("required_fields","fields","required","result_fields","required_keys"):
        if isinstance(contract.get(k),(list,dict)):
            return required(contract[k])
    return list(contract)


def check_package(path, expected):
    warnings = []
    with zipfile.ZipFile(path) as z:
        if z.testzip():
            raise ValueError("bad zip CRC")
        names = set(z.namelist())
        for n in names:
            if not n.endswith((".xml",".rels")):
                continue
            root = parse(z.read(n))
            if n.endswith(".rels"):
                for v in root:
                    if v.get("TargetMode")=="External":
                        continue
                    target = unquote(v.get("Target").split("#")[0])
                    if not target:
                        continue
                    resolved = posixpath.normpath(posixpath.join(posixpath.dirname(posixpath.dirname(n)),target)).lstrip("/")
                    if resolved not in names:
                        warnings.append(f"missing {resolved} via {n}")
    d = Deck(path)
    if len(d.original)!=expected:
        warnings.append("slide count after save")
    for j,(_,p) in enumerate(d.original,1):
        g = get(d.read(p),"p:cSld/p:spTree")
        if not xmltext(g):
            warnings.append(f"p{j}: no editable text")
        ids = [v.get("id") for v in g.iter(q("p:cNvPr"))]
        if len(ids)!=len(set(ids)):
            warnings.append(f"p{j}: duplicate shape id")
        note = d.target(p,kind="notesSlide")
        if not note or not any(role(s)=="body" and xmltext(s) for s in get(d.read(note),"p:cSld/p:spTree")):
            warnings.append(f"p{j}: empty notes")
        if not d.target(p,kind="slideLayout"):
            warnings.append(f"p{j}: missing layout")
    return warnings


def geometry(j, data, alerts):
    for a,b in combinations(data["visible"],2):
        if not (a["box"] and b["box"] and a["text"] and b["text"]):
            continue
        x,y,w,h = a["box"]
        l,t,u,v = b["box"]
        area = max(0,min(x+w,l+u)-max(x,l))*max(0,min(y+h,t+v)-max(y,t))
        if area > .06*min(w*h,u*v):
            alerts.append(f"p{j}: inspect overlapping text frames {a['id']}, {b['id']}")
    for e in data["edits"]:
        if e.get("kind")!="sp" or not e.get("pt"):
            continue
        size = e["pt"]
        width,height = e["box"][2:]
        lines = sum(max(1,math.ceil(sum(1 if ord(c)>255 else .53 for c in line)*size/max(1,width-10)))
                    for line in e["now"].split("\n"))
        if 1.12*lines*size > height+1:
            alerts.append(f"p{j}: estimated overflow shape {e['id']}")


def numbers(s):
    return set(re.findall(r"(?<![A-Za-z\d])[-+]?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?%?",s.replace("−","-")))


def verify_slide(j,s,root,book,record,alerts):
    evidence = s.get("evidence",[])
    if not evidence:
        alerts.append(f"p{j}: missing evidence")
    for e in evidence:
        e["check"] = check(e,root,book)
        if e["check"] not in ("visual_review_recorded","quote_located"):
            alerts.append(f"p{j}: {e['check']} {e.get('locator','')}")
    visible = "\n".join(k["text"] for k in record["visible"])
    if norm(s["title"]) not in norm(visible):
        alerts.append(f"p{j}: planned title absent")
    if not s.get("notes") or norm(s["notes"]) in norm(visible):
        alerts.append(f"p{j}: notes missing or repeat slide")
    source = " ".join(str(e.get(k,"")) for e in evidence for k in ("quote","locator","visual_check"))
    seen = numbers(source)
    for derivation in s.get("derived",[]):
        if derivation.get("formula") and derivation.get("inputs"):
            seen |= numbers(str(derivation.get("value","")))
    for mark in s.get("nondata",[]):
        if mark.get("reason"):
            seen |= numbers(str(mark["value"]))
    extra = numbers(visible+"\n"+s["notes"]+"\n"+s["claim"])-seen
    if extra:
        alerts.append(f"p{j}: numbers to reconcile {sorted(extra)}")
    geometry(j,record,alerts)


def render(src,output,report,warnings,provided=None):
    pdf = src.with_suffix(".pdf")
    if provided:
        path = Path(provided)
        if path.stat().st_mtime < src.stat().st_mtime:
            raise ValueError("stale PDF")
        if path.resolve()!=pdf.resolve():
            shutil.copyfile(path,pdf)
        report["renderer"] = "external, see review"
    else:
        engine = shutil.which("soffice") or shutil.which("libreoffice")
        if not engine:
            raise RuntimeError("no Office renderer found")
        report["renderer"] = run([engine,"--version"],15).strip()
        with tempfile.TemporaryDirectory(dir=Path.cwd()) as tmp:
            tmp = Path(tmp)
            run([engine,"-env:UserInstallation="+(tmp/"profile").as_uri(),"--headless","--convert-to",
                 "pdf","--outdir",tmp,src.resolve()],105)
            shutil.copyfile(tmp/pdf.name,pdf)
    if not pdf.read_bytes().startswith(b"%PDF"):
        raise ValueError("not PDF")
    report["pdf"] = pdf.name
    report["pdf_sha256"] = sha(pdf)
    texts = pages(pdf)
    report["pdf_pages"] = len(texts)
    if len(texts)!=len(report["slides"]):
        warnings.append("PDF page count differs")
    for j,(row,txt) in enumerate(zip(report["slides"],texts),1):
        for s in row["visible"]:
            if s["text"] and any(norm(line) and norm(line) not in norm(txt) for line in s["text"].splitlines()):
                warnings.append(f"p{j}: PDF text check shape {s['id']} (inspect extraction order or clipping)")
    if shutil.which("pdffonts"):
        report["pdf_fonts"] = run(["pdffonts",pdf]).splitlines()[2:]
    if shutil.which("pdftoppm"):
        run(["pdftoppm","-scale-to",1250,"-png",pdf,output/"preview"])
        report["png"] = sorted(p.name for p in output.glob("preview-*.png"))


def finish(case,plan,out,report):
    issues = report["issues"]
    results = dict(plan.get("fields",{}))
    results.setdefault("slides",report["slides"])
    results.setdefault("sources",report["sources"])
    results.setdefault("uncertainty",report["uncertainty"])
    results.setdefault("change_log",plan.get("changes",[]))
    results.setdefault("artifacts",{k:report[k] for k in ("deck","pdf","png") if k in report})
    results.setdefault("main_result",plan.get("thesis"))
    results.update(case_id=case["case_id"],status="partial",audit_file="audit.json")
    for key in required(case.get("output_contract",{})):
        if key and (key not in results or results[key] is None):
            issues.append("fill contract field or adapt contract parser: "+key)
            results[key] = None
    if not report.get("review"):
        issues.append("pending visual and scientific review")
    if not issues and report.get("pdf") and not plan.get("partial"):
        results["status"]="complete"
    report["status"] = results["status"]
    results["issues"] = issues
    dump(out/"audit.json",report)
    dump(out/"result.json",results)
    print(results["status"],len(report["slides"]),"slides",len(issues),"issues",issues[:12])


def build(args):
    case, plan = load(args.case), load(args.plan)
    out = Path(args.out)
    out.mkdir(parents=True,exist_ok=True)
    root = Path(args.index).parent
    book = load(args.index)
    src = Path(plan["base"])
    if args.verify_pdf:
        previous = load(out/"audit.json")
        if (previous["base_sha256"]!=sha(src) or previous["case_sha256"]!=sha(args.case)
            or previous["index_sha256"]!=sha(args.index) or previous["plan_sha256"]!=sha(args.plan)):
            raise ValueError("case, base, index or plan changed: rebuild first")
    elif (out/"audit.json").exists():
        # Retire only artifacts named by the previous build in this case's own output directory.
        old = load(out/"audit.json")
        if old.get("case_id")!=case["case_id"]:
            raise ValueError("use a separate output directory per case")
        retired = None
        for name in [old.get("pdf"), *old.get("png",[])]:
            if not name or Path(name).name!=name or not name.endswith((".pdf",".png")):
                continue
            path = out/name
            if path.is_file() and not path.is_symlink():
                if retired is None:
                    retired = Path(tempfile.mkdtemp(prefix="prior-render-",dir=Path.cwd()))
                shutil.move(str(path),retired/name)
    alerts = []
    report = dict(case_id=case["case_id"],issues=alerts,slides=[],sources={k:dict(file=Path(v["file"]).name,
              sha256=v.get("sha256"),error=v.get("error")) for k,v in book.items()},uncertainty=plan.get("uncertainty",[]),
              changes=plan.get("changes",[]),review=None,python=platform.python_version(),
              base=src.name,plan_sha256=sha(args.plan),constraints=plan.get("constraints",{}),
              index_sha256=sha(args.index),case_sha256=sha(args.case))
    start = time.monotonic()
    try:
        for k,v in book.items():
            if not Path(v["file"]).is_file() or sha(v["file"])!=v.get("sha256"):
                alerts.append("missing or changed source "+k)
        d = Deck(src)
        report.update(base_sha256=sha(src),points=d.size,theme_fonts=d.inventory()["theme_fonts"])
        slides = plan["slides"]
        if not slides:
            raise ValueError("no slides")
        c = plan.get("constraints",{})
        duration = sum(s.get("seconds",0) for s in slides)
        report["seconds"] = duration
        if any(s.get("seconds",0)<=0 for s in slides) or duration>c.get("seconds",float("inf")):
            alerts.append("recheck speaking time")
        if len(slides)!=c.get("count",len(slides)) or len(slides)>c.get("max",len(slides)) or len(slides)<c.get("min",1):
            alerts.append("page budget")
        for j,s in enumerate(slides,1):
            anchors = [f"{e['source']} p.{e['page']} {e['locator']}" for e in s.get("evidence",[])]
            notes = s["notes"] + (("\n\n"+" | ".join(anchors)) if anchors else "")
            row = d.slide(s,notes)
            row.update({k:v for k,v in s.items() if k!="items"})
            row["page"] = j
            report["slides"].append(row)
            verify_slide(j,s,root,book,row,alerts)
        alerts.extend(d.warnings)
        target = out/Path(plan.get("filename","talk.pptx")).name
        if target.suffix!=".pptx" or target.resolve()==src.resolve():
            raise ValueError("use a separate .pptx output")
        if args.verify_pdf:
            if load(out/"audit.json")["deck_sha256"]!=sha(target) or load(out/"audit.json")["plan_sha256"]!=sha(args.plan):
                raise ValueError("regenerate after changes")
        else:
            d.save(target)
        report.update(deck=target.name,deck_sha256=sha(target))
        alerts.extend(check_package(target,len(slides)))
        dump(out/"evidence.json",report["slides"])
        (out/"notes.md").write_text("\n\n".join(f"## {j}. {s['title']} ({s.get('seconds',0)}s)\n\n{s['notes']}"
            for j,s in enumerate(slides,1)),encoding="utf8")
        dump(out/"plan.json",plan)
        dump(out/"audit.json",report)
        dump(out/"result.json",dict(case_id=case["case_id"],status="partial",issues=["render pending"],slides=report["slides"]))
        if args.draft:
            alerts.append("draft: no render")
        else:
            render(target,out,report,alerts,args.verify_pdf)
    except Exception as ex:
        alerts.append(f"failed: {type(ex).__name__}: {ex}")
        raise
    finally:
        report["script_seconds"]=round(time.monotonic()-start,3)
        finish(case,plan,out,report)


def finalize(args):
    out = Path(args.out)
    case, plan, review = load(args.case), load(args.plan), load(args.finalize)
    report = load(out/"audit.json")
    if report["case_id"]!=case["case_id"] or report["plan_sha256"]!=sha(args.plan):
        raise ValueError("case or plan changed: rebuild")
    if (sha(args.case)!=report["case_sha256"] or sha(plan["base"])!=report["base_sha256"]
            or sha(args.index)!=report["index_sha256"]):
        raise ValueError("case, base or index changed: rebuild")
    for key,rec in load(args.index).items():
        if rec.get("sha256") and sha(rec["file"])!=report["sources"][key]["sha256"]:
            raise ValueError("source changed: "+key)
    for k in ("deck","pdf"):
        if not report.get(k) or sha(out/report[k])!=report[k+"_sha256"]:
            raise ValueError("missing or changed artifact: "+k)
    if not all(review.get(k) for k in ("science","render","template","contract")):
        raise ValueError("record concrete checks in science, render, template and contract")
    if len(review["render"])!=len(report["slides"]):
        raise ValueError("record one render observation per slide")
    report["review"] = review
    report["issues"] = [i for i in report["issues"] if i!="pending visual and scientific review"]
    report["issues"].extend(review.get("unresolved",[]))
    finish(case,plan,out,report)


if __name__=="__main__":
    p = argparse.ArgumentParser()
    p.add_argument("--inspect")
    p.add_argument("--case",default="/input/case.json")
    p.add_argument("--index",default="ledger/index.json")
    p.add_argument("--plan",default="plan.json")
    p.add_argument("--out",default="/app/output")
    p.add_argument("--draft",action="store_true")
    p.add_argument("--finalize",help="review JSON for existing deck and PDF")
    p.add_argument("--verify-pdf",help="validate separately exported PDF against unchanged draft")
    a = p.parse_args()
    if a.inspect:
        print(json.dumps(Deck(a.inspect).inventory(),ensure_ascii=False,indent=2))
    elif a.finalize:
        finalize(a)
    else:
        build(a)
