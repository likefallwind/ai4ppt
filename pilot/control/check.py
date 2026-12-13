"""Check the two handwritten controls. Edits are made on disposable copies."""
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
import subprocess
from zipfile import ZipFile
from xml.etree import ElementTree as ET

import fitz
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Inches

root = Path(__file__).resolve().parent
pair = Image.new("RGB",(1600,1800),"white")

def render(path, tmp):
    subprocess.run(["libreoffice", "-env:UserInstallation="+(tmp/"lo").as_uri(), "--headless",
                    "--convert-to","pdf","--outdir",str(tmp),str(path)],check=True,timeout=45)
    if path.stem == "deck":
        (path.with_suffix(".pdf")).write_bytes((tmp/"deck.pdf").read_bytes())
    pdf = fitz.open(tmp/(path.stem+".pdf"))
    assert len(pdf) == 4
    return pdf

def chart(deck):
    return next(s.chart for s in deck.slides[3].shapes if s.has_chart)

def table(deck):
    return next(s.table for s in deck.slides[0].shapes if s.has_table)

def structure(path, values):
    with ZipFile(path) as z:
        sheets = [n for n in z.namelist() if n.endswith(".xlsx")]
        assert len(sheets) == 1
        with ZipFile(BytesIO(z.read(sheets[0]))) as wb:
            cells = ET.fromstring(wb.read("xl/worksheets/sheet1.xml")).findall(".//{*}c")
            nums = [float(c.findtext("{*}v")) for c in cells if c.get("t","n")=="n"]
            assert nums == values, nums
        network = ET.fromstring(z.read("ppt/slides/slide3.xml"))
        assert not any(n.startswith("ppt/media/") and not n.endswith("/") for n in z.namelist())
        return {tag:len(network.findall(".//{*}"+tag))
                for tag in ("grpSp","cxnSp","stCxn","endCxn")}

def check(route, col, tmp):
    path = root/route/"deck.pptx"
    deck = Presentation(path)
    notes = [s.notes_slide.notes_text_frame.text for s in deck.slides]
    assert len(notes)==4 and all(notes)
    assert list(chart(deck).series[0].values)==[.5,.75,1]
    assert [''.join(c.text for c in r.cells) for r in table(deck).rows][1:]==['000','011','101','110']
    counts = structure(path,[.5,.75,1])
    with render(path,tmp) as pdf:
        for i,page in enumerate(pdf):
            pix = page.get_pixmap(matrix=fitz.Matrix(800/page.rect.width,450/page.rect.height))
            pair.paste(Image.frombytes("RGB",(pix.width,pix.height),pix.samples),(800*col,450*i))
    table(deck).cell(1,2).text = "TEST"
    deck.slides[0].notes_slide.notes_text_frame.text += " TEST"
    data = CategoryChartData()
    data.categories = [c.label for c in chart(deck).plots[0].categories]
    data.add_series("正确率",[.25,.75,1],"0%")
    chart(deck).replace_data(data)
    groups = [s for s in deck.slides[2].shapes if s.shape_type==MSO_SHAPE_TYPE.GROUP]
    if groups:
        group = groups[0]
        group.top += Inches(.4)
        group.shapes[0].text = "TEST"
    edited = tmp/"edited.pptx"
    deck.save(edited)
    reopened = Presentation(edited)
    assert table(reopened).cell(1,2).text=="TEST"
    assert reopened.slides[0].notes_slide.notes_text_frame.text==notes[0]+" TEST"
    assert list(chart(reopened).series[0].values)==[.25,.75,1]
    structure(edited,[.25,.75,1])
    if groups:
        moved = next(s for s in reopened.slides[2].shapes if s.shape_type==MSO_SHAPE_TYPE.GROUP)
        assert moved.top==group.top and moved.shapes[0].text=="TEST"
    with render(edited,tmp) as pdf:
        assert "TEST" in pdf[0].get_text()
        assert pdf[3].get_text().splitlines().count("25%") >= 2, pdf[3].get_text()
        if groups:
            assert "TEST" in pdf[2].get_text()
    print(route,counts,"roundtrip passed")

for col, route in enumerate(["py","js"]):
    with TemporaryDirectory() as d:
        check(route,col,Path(d))
pair.save(root/"comparison.png")
