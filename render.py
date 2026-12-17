"""Render the delivered PPTX, not a surrogate, and audit real PDFs."""
import hashlib
import posixpath
import xml.etree.ElementTree as ET
import re
import shutil
import subprocess
import tempfile
import unicodedata
from pathlib import Path
from zipfile import ZipFile

def sha(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()

def normalized(text):
    return " ".join(unicodedata.normalize("NFC", text).replace("\u00ad", "").split())

def visible(text):
    return re.sub(r"[\W_]+", "", unicodedata.normalize("NFKC", text)).casefold()

def chart_checks(prs, slide_index, page):
    from pptx.oxml.ns import qn
    import fitz
    checks=[]
    for shape in prs.slides[slide_index].shapes:
        if not shape.has_chart: continue
        chart=shape.chart._element
        plot=chart.find(".//"+qn("c:plotArea"))
        axes=plot.findall(qn("c:catAx")) if plot is not None else []
        if not axes or all(any(x is not None and x.get("val") in vals for x,vals in (
            (ax.find(qn("c:delete")),{"1","true"}),(ax.find(qn("c:tickLblPos")),{"none"}))) for ax in axes):
            continue
        labels=[]
        for node in plot.iter(qn("c:cat")):
            for value in node.iter(qn("c:v")):
                if value.text and value.text not in labels:
                    labels.append(value.text)
        labels=[x for x in labels if visible(x)]
        if not labels: continue
        if None in (shape.left,shape.top,shape.width,shape.height): continue
        r=page.rect
        sx=r.width/prs.slide_width; sy=r.height/prs.slide_height
        clip=fitz.Rect(r.x0+sx*shape.left,r.y0+sy*shape.top,
                      r.x0+sx*(shape.left+shape.width),r.y0+sy*(shape.top+shape.height))
        fragments=[visible(t) for t in page.get_text(clip=clip).splitlines()]
        matched=[label for label in labels if any(visible(label) in f for f in fragments)]
        checks.append({"shape_id":shape.shape_id,"category_labels_found":matched,
                       "category_count":len(labels),"status":"visible" if matched else "unverified"})
    return checks

def render(pptx, out, slide_specs):
    tools = (shutil.which("soffice") or shutil.which("libreoffice"),
             shutil.which("pdftoppm"), shutil.which("pdftotext"))
    if not all(tools):
        raise RuntimeError("LibreOffice and Poppler (pdftoppm, pdftotext) are required for a real preview")
    office, raster, extract = tools
    pptx, out = Path(pptx).resolve(), Path(out).resolve()
    with tempfile.TemporaryDirectory(prefix="lo-layout-") as d:
        profile = (Path(d) / "profile").resolve().as_uri()
        p = subprocess.run([office, "-env:UserInstallation=" + profile, "--headless", "--convert-to",
                            "pdf:impress_pdf_Export", "--outdir", d, str(pptx)],
                           capture_output=True, timeout=120, check=True)
        pdf = Path(d) / (pptx.stem + ".pdf")
        if not pdf.is_file() or pdf.stat().st_size < 200:
            raise RuntimeError("LibreOffice did not create a real PDF")
        pages = []
        temp = Path(d) / "page"
        subprocess.run([raster, "-r", "120", "-png", str(pdf), str(temp)],
                       capture_output=True, timeout=120, check=True)
        pngs = sorted(Path(d).glob("page-*.png"), key=lambda x:int(x.stem.rsplit("-",1)[1]))
        if len(pngs) != len(slide_specs):
            raise ValueError(f"rendered page count {len(pngs)}, planned {len(slide_specs)}")
        previews = out / "previews"
        previews.mkdir()
        from pptx import Presentation
        native=Presentation(pptx)
        import fitz
        with fitz.open(str(pdf)) as doc:
            page_witness=[]
            for j,page in enumerate(doc):
                fragments=[visible(b[4]) for b in page.get_text("blocks") if len(b)>6 and b[6]==0]
                r=page.rect; sx=r.width/native.slide_width; sy=r.height/native.slide_height
                for shape in native.slides[j].shapes:
                    if not shape.has_text_frame or not shape.text.strip() or None in (shape.left,shape.top,shape.width,shape.height):
                        continue
                    clip=fitz.Rect(r.x0+sx*shape.left,r.y0+sy*shape.top,
                                 r.x0+sx*(shape.left+shape.width),r.y0+sy*(shape.top+shape.height)) & r
                    if not clip.is_empty:
                        fragments.append(visible(page.get_text(clip=clip)))
                # Native PDF object order preserves the logical flow of a wrapped paragraph.
                fragments.append(visible(page.get_text(sort=False)))
                page_witness.append((fragments,chart_checks(native,j,page)))
        for i, (fp, spec) in enumerate(zip(pngs, slide_specs),1):
            actual = previews / f"slide-{i:03d}.png"
            shutil.copyfile(fp,actual)
            raw = subprocess.run([extract,"-f",str(i),"-l",str(i),"-layout",str(pdf),"-"],
                                 capture_output=True,timeout=15,check=True).stdout.decode("utf-8","replace")
            flat = visible(raw)
            fragments,charts=page_witness[i-1]
            requirements = [spec.get("title","")] + list(spec.get("bullets", []))
            misses = [v for v in requirements if visible(v) and not any(visible(v) in f for f in [flat,*fragments])]
            # Independent PDF text blocks preserve wrapped body when -layout interleaves adjacent columns.
            pages.append({"slide":i,"preview":f"previews/{actual.name}","sha256":sha(actual),
                          "chart_category_witness":charts, "text_missing_from_pdf":misses,
                          "render_text_check":"needs_review" if misses else "pass"})
        shutil.copyfile(pdf,out/"presentation.pdf")
    return {"engine":"LibreOffice Impress","pdf":"presentation.pdf","pdf_sha256":sha(out/"presentation.pdf"),
            "input_pptx_sha256":sha(pptx),"pages":pages,"scope":"visual preview + text witness, not a scientific or overlap certification"}

def template_witness(original, created):
    """Template leaves must match by contents. Notes masters may have their own theme."""
    def parts(path):
        with ZipFile(path) as z:
            if z.testzip() is not None:
                raise ValueError("invalid ZIP member in PowerPoint package")
            pools = {}
            entries=set(z.namelist())
            masters=[]
            for key in ("slideMasters","slideLayouts"):
                base=f"ppt/{key}/"
                paths=[n for n in entries if n.startswith(base) and n.endswith(".xml") and "/" not in n[len(base):]]
                pools[key]={hashlib.sha256(z.read(n)).hexdigest() for n in paths}
                if key=="slideMasters": masters=paths
            used_themes=set()
            for n in masters:
                parent,name=posixpath.split(n)
                rel=posixpath.join(parent,"_rels",name+".rels")
                if rel not in entries: continue
                for element in ET.fromstring(z.read(rel)):
                    if not element.get("Type","").endswith("/theme") or element.get("TargetMode")=="External":
                        continue
                    t=element.get("Target","")
                    dest=t[1:] if t.startswith("/") else posixpath.normpath(posixpath.join(parent,t))
                    if dest in entries: used_themes.add(dest)
            pools["theme"]={hashlib.sha256(z.read(n)).hexdigest() for n in used_themes}
            return pools
    a,b=parts(original),parts(created)
    result={k:{"source_parts":len(a[k]),"output_parts":len(b[k]),"matching_parts":len(a[k]&b[k]),
               "all_output_parts_from_template":bool(b[k]) and b[k] <= a[k]} for k in a}
    return result
