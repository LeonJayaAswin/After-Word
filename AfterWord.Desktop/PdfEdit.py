import json, os, pathlib, sys
sys.path.insert(0, str(pathlib.Path(__file__).parent))
import pymupdf as pdf

fonts = {"ArialMT":"arial.ttf","Arial-BoldMT":"arialbd.ttf","TimesNewRomanPSMT":"times.ttf",
         "TimesNewRomanPS-BoldMT":"timesbd.ttf","CourierNewPSMT":"cour.ttf",
         "Arial-ItalicMT":"ariali.ttf","TimesNewRomanPS-ItalicMT":"timesi.ttf"}

def spans(page):
    for block in page.get_text("dict", flags=0)["blocks"]:
        for line in block.get("lines", []):
            for span in line["spans"]:
                if span["text"].strip() and line["dir"] == (1, 0):
                    yield span

def render(page, folder):
    page.get_pixmap(matrix=pdf.Matrix(2,2)).save(folder/"page.png")
    items = []
    for span in spans(page):
        x,y,r,b = span["bbox"]
        items.append(dict(Text=span["text"], X=x,Y=y,Width=r-x,Height=b-y,Size=span["size"],
                          Font=span["font"],Color=span["color"]))
    (folder/"page.json").write_text(json.dumps(dict(Width=page.rect.width,Height=page.rect.height,Items=items)))

def replace(page, idx, value):
    lines = list(spans(page))
    span = lines[idx]
    if span["font"] not in fonts or page.rotation:
        raise ValueError("This font or rotation is unsupported for precise editing.")
    path = os.path.join(os.environ["WINDIR"],"Fonts",fonts[span["font"]])
    font = pdf.Font(fontfile=path)
    if any(not font.has_glyph(ord(c)) for c in value):
        raise ValueError("The original typeface cannot display one of these characters.")
    x,y,r,b = span["bbox"]
    end = x + font.text_length(value, fontsize=span["size"])
    limit = min([page.rect.width]+[s["bbox"][0] for s in lines if s["bbox"][0]>=r and y<s["origin"][1]<b])
    if end > limit + .1:
        raise ValueError("Please shorten this line to fit the available space.")
    rect = pdf.Rect(x+.1,span["origin"][1]-span["size"]*.45,r-.1,span["origin"][1]-.1)
    page.add_redact_annot(rect,fill=False)
    page.apply_redactions(images=0, graphics=0)
    if value:
        page.insert_text(span["origin"],value,fontname="AW"+pathlib.Path(path).stem,fontfile=path,
                         fontsize=span["size"],color=pdf.sRGB_to_pdf(span["color"]))

if __name__ == "__main__":
    folder = pathlib.Path(sys.argv[1])
    try:
        with pdf.open(folder/"source.pdf") as doc:
            page = doc[int(sys.argv[2])]
            if len(sys.argv)>3:
                replace(page,int(sys.argv[3]),(folder/"input.txt").read_text(encoding="utf-8-sig"))
                doc.save(folder/"edited.pdf",garbage=4,deflate=True)
            render(page,folder)
    except Exception as error:
        (folder/"error.txt").write_text(str(error),encoding="utf8")
        sys.exit(1)
