# Usage: python3 drive.py <gridcraft binary> <label> [test ...]   Drives the real app, one fresh app per test.
import json, os, re, shutil, socket, subprocess, sys, tempfile, time, zipfile
binary, label, only = sys.argv[1], sys.argv[2], sys.argv[3:]
here = os.path.dirname(os.path.abspath(__file__)); out = os.path.join(here, "out-" + label); os.makedirs(out, exist_ok=True)
port, token = 7994, "ab" * 32
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"; DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
class App:
    def __init__(self, env=None):
        self.home = tempfile.mkdtemp(prefix="home-", dir=here); self.err = open(os.path.join(out, "stderr.log"), "a")
        if os.environ.get("EXTRA_FONTS"): shutil.copytree(os.environ["EXTRA_FONTS"], os.path.join(self.home, ".fonts"))
        e = dict(os.environ, HOME=self.home, XDG_CONFIG_HOME=self.home, GRIDCRAFT_CONTROL_TOKEN=token, **(env or {}))
        self.p = subprocess.Popen([binary, "--control", str(port), "--automation-read-root", out, "--automation-write-root", out], env=e, stdout=self.err, stderr=self.err)
        for _ in range(200):
            try: self.s = socket.create_connection(("127.0.0.1", port), 1); break
            except OSError:
                if self.p.poll() is not None: raise SystemExit(f"app ended at startup: {self.p.returncode}")
                time.sleep(0.2)
        self.s.settimeout(20); self.f = self.s.makefile("rw"); self.n = 0; self.call("auth", token=token); time.sleep(1.5)
    def ask(self, method, **params):
        self.n += 1; self.f.write(json.dumps({"id": self.n, "method": method, "params": params}) + "\n"); self.f.flush()
        while True:
            line = self.f.readline()
            if not line: return {"ok": False, "error": "connection closed"}
            r = json.loads(line)
            if r.get("id") == self.n: return r
    def call(self, method, **params):
        r = self.ask(method, **params)
        if not r.get("ok"): raise AssertionError(f"{method} {params}: {r.get('error')}")
        return r.get("result") or {}
    def run(self, command, **params): return self.call("engine.execute", command=command, params=params)
    def fails(self, command, **params):
        r = self.ask("engine.execute", command=command, params=params)
        if r.get("ok"): raise AssertionError(f"{command} {params} should be refused")
        return r["error"]
    def set(self, cell, text): self.run("cell.set", cell=cell, input=text)
    def fill(self, cell, rows): self.run("range.setValues", range=cell, values=rows)
    def read(self, rng, **k): return self.call("sheet.read", range=rng, **k)["values"]
    def one(self, cell, **k): return self.read(cell, **k)[0][0]
    def key(self, key, **k): self.call("ui.key", key=key, **k); time.sleep(0.35)
    def text(self, text): self.call("ui.text", text=text); time.sleep(0.35)
    def shot(self, name): self.call("ui.screenshot", path=os.path.join(out, name + ".png"))
    def save(self, name): p = os.path.join(out, name); self.call("app.save", path=p); return p
    def open(self, path): r = self.ask("app.open", path=path); time.sleep(1); return r.get("error")  # import notes come back as an error
    def active(self): return self.call("document.inspect")
    def end(self): self.p.kill(); self.p.wait(); shutil.rmtree(self.home, ignore_errors=True)
def same(what, got, want):
    if got != want: raise AssertionError(f"{what}: got {got!r}, expected {want!r}")
    print("     ok", what, flush=True)
def part(path, name): return zipfile.ZipFile(path).read(name).decode()
def xlsx(name, body, sst=None):
    p = os.path.join(out, name); types = '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' + '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' * bool(sst)
    with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' + types + "</Types>")
        z.writestr("_rels/.rels", f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{DOC}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr("xl/workbook.xml", f'<?xml version="1.0"?><workbook xmlns="{MAIN}" xmlns:r="{DOC}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>')
        z.writestr("xl/_rels/workbook.xml.rels", f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{DOC}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId3" Type="{DOC}/styles" Target="styles.xml"/>' + (f'<Relationship Id="rId2" Type="{DOC}/sharedStrings" Target="sharedStrings.xml"/>' if sst else "") + "</Relationships>")
        z.writestr("xl/worksheets/sheet1.xml", f'<?xml version="1.0"?><worksheet xmlns="{MAIN}">{body}</worksheet>')
        z.writestr("xl/styles.xml", f'<?xml version="1.0"?><styleSheet xmlns="{MAIN}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="1"><xf/></cellXfs></styleSheet>')
        if sst: z.writestr("xl/sharedStrings.xml", sst)
    return p
def ods(name, names, active):
    p = os.path.join(out, name); T = "urn:oasis:names:tc:opendocument:xmlns:"
    sheets = "".join(f'<table:table table:name="{n}"><table:table-row><table:table-cell office:value-type="string"><text:p>on {n}</text:p></table:table-cell></table:table-row></table:table>' for n in names)
    with zipfile.ZipFile(p, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet")
        z.writestr("content.xml", f'<?xml version="1.0"?><office:document-content xmlns:office="{T}office:1.0" xmlns:table="{T}table:1.0" xmlns:text="{T}text:1.0"><office:body><office:spreadsheet>{sheets}</office:spreadsheet></office:body></office:document-content>')
        z.writestr("settings.xml", f'<?xml version="1.0"?><office:document-settings xmlns:office="{T}office:1.0" xmlns:config="{T}config:1.0"><office:settings><config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views"><config:config-item-map-entry><config:config-item config:name="ActiveTable" config:type="string">{active}</config:config-item></config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set></office:settings></office:document-settings>')
    return p

def accounting_print_5797(a):
    a.fill("A1", [[12.5], [1234.56], [-7]]); a.run("home.numberFormat", range="A1:A3", code='_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)')
    p = os.path.join(out, "accounting.pdf"); a.run("file.exportPdf", path=p); a.shot("5797-grid"); b = open(p, "rb").read(); print("      cells", re.findall(rb"\((?:[^()\\]|\\.)*\) Tj|<[0-9A-F]+> Tj", b)[:12]); same("PDF written", b[:4], b"%PDF")
def table_funnel_5806(a):
    a.fill("A1", [["Item", "Qty"], ["a", 1], ["b", 2], ["a", 3]]); a.run("insert.table", range="A1:B4", header=True); a.run("selection.set", cell="A2")
    a.shot("5806-before"); a.run("data.filterBy", column="A", values=["a"]); time.sleep(0.5); a.shot("5806-after")
def clear_advanced_5896(a):
    a.fill("A1", [["Amount"], [10], [20], [30], [40]]); a.fill("D1", [["Amount"], [">15"]]); a.set("F1", "=SUBTOTAL(109,A2:A5)")
    a.run("data.advancedFilter", range="A1:A5", criteria="D1:D2"); same("sum of the shown rows", a.one("F1"), 90); a.shot("5896-filtered")
    p = a.save("advanced.xlsx"); a.open(p); a.run("data.clearFilter"); same("Clear after reopening shows all", a.one("F1"), 100); a.shot("5896-cleared")
    a.run("edit.undo"); same("undo hides them again", a.one("F1"), 90)
def ods_sheet_5897(a):
    a.open(ods("saved-on-third.ods", ["First", "Second", "Third"], "Third")); same("opens on Third", a.one("A1"), "on Third"); a.shot("5897")
    a.open(ods("renamed.ods", ["ab", "a/b", "Third"], "a/b")); same("a sheet renamed on import", a.one("A1"), "on a/b")
def phonetic_5899(a):
    body = '<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row></sheetData>'
    p = xlsx("phonetic.xlsx", body, f'<?xml version="1.0"?><sst xmlns="{MAIN}" count="2" uniqueCount="2"><si><t>東京都</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh><phoneticPr fontId="1"/></si><si><t>東京都</t><phoneticPr fontId="0"/></si></sst>')
    same("opens without a warning", a.open(p), None); a.shot("5899"); same("no message", a.call("ui.inspect").get("message"), None)
    a.set("C1", "x"); s = part(a.save("phonetic-saved.xlsx"), "xl/sharedStrings.xml"); same("readings kept", "トウキョウ" in s, True)
def quoted_list_5900(a):
    alt = '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:x12ac="http://schemas.microsoft.com/office/spreadsheetml/2011/1/ac" Requires="x12ac"><x12ac:list>"RED,GREEN",BLUE</x12ac:list></mc:Choice><mc:Fallback><formula1>"RED,GREEN,BLUE"</formula1></mc:Fallback></mc:AlternateContent>'
    a.open(xlsx("quoted.xlsx", f'<sheetData/><dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="C1">{alt}</dataValidation></dataValidations>'))
    a.set("A1", "x"); s = part(a.save("quoted-saved.xlsx"), "xl/worksheets/sheet1.xml"); same("quoted list kept", '<x12ac:list>"RED,GREEN",BLUE</x12ac:list>' in s and '<formula1>"RED,GREEN,BLUE"</formula1>' in s, True)
def labels(a, n=16): return [r[0] for r in a.read(f"A1:A{n}") if r[0]]
def subtotal_5905(a):
    a.fill("A1", [["Item", "Cost"], ["Food", 10], ["Food", 5], ["Rent", 7]]); a.run("data.subtotal", range="A1:B4", groupBy="A", columns=["B"]); first = labels(a); a.shot("5905-first")
    a.run("selection.set", cell="A2"); a.run("data.subtotal", groupBy="A", function="sum", columns=["B"]); same("twice gives the same rows", labels(a), first)
    a.run("data.subtotal", groupBy="A", function="count", columns=["B"], replace=False); two = labels(a); same("replace off keeps both", ("Food Total" in two, "Food Count" in two), (True, True)); a.shot("5905-both")
    a.run("selection.set", cell="A2"); a.call("ui.dialog", name="subtotal"); time.sleep(0.6); a.shot("5905-dialog"); same("dialog ticked", a.call("ui.inspect")["dialog"] is not None, True)
    a.call("ui.dialog.set", field="columnsText", value="B"); a.call("ui.dialog.confirm"); same("dialog replaces them all", labels(a), first)
def differences_5932(a):
    a.fill("A1", [[1, 1], [1, 2], [3, 3]])
    for kind, want in (("rowDifferences", "B2"), ("columnDifferences", "A3,B2:B3")):
        a.run("selection.set", range="A1:B3", active="A1"); a.call("ui.dialog", name="goToSpecial"); time.sleep(0.5)
        if kind == "rowDifferences": a.shot("5932-dialog")
        a.call("ui.dialog.set", field="kind", value=kind); a.call("ui.dialog.confirm"); time.sleep(0.4); same(kind, a.active()["selection"], want); a.shot("5932-" + kind)
def enter_after_close_5933(a):
    a.set("A1", "copied"); a.run("selection.set", cell="A1"); a.run("edit.copy"); time.sleep(0.4); a.shot("5933-copied"); source = a.call("window.list")[0]["window"]
    if sys.platform != "darwin": a.run("file.new"); time.sleep(1.5); a.call("window.activate", window=source)  # closing the last window ends the app there
    a.run("file.close", force=True, document=True); time.sleep(1.5)
    if sys.platform == "darwin": a.run("file.new"); time.sleep(1.5)
    a.run("selection.set", cell="C3")
    a.text("keep"); a.key("Enter"); same("typed", a.one("C3"), "keep"); a.run("selection.set", cell="C3"); a.key("Enter"); same("Enter keeps the entry", a.one("C3"), "keep"); same("and moves down", a.active()["selection"], "C4"); a.shot("5933-after")
    a.run("selection.set", cell="C3"); a.run("edit.copy"); a.run("selection.set", cell="E5"); a.key("Enter"); same("Enter still pastes an open workbook's copy", a.one("E5"), "keep")
def optional_lambda_5934(a):
    f = "=LAMBDA(x,[y],IF(ISOMITTED(y),x*2,x+y))"; a.set("A1", f + "(5)"); a.set("A2", f + "(5,1)"); a.set("A3", "=LAMBDA([y],ISOMITTED(y))()")
    same("values", [r[0] for r in a.read("A1:A3")], [10, 6, True]); p = a.save("lambda.xlsx"); x = part(p, "xl/worksheets/sheet1.xml"); print("     saved", re.findall("<f[^>]*>(.*?)</f>", x)); a.open(p)
    a.run("formulas.calculateNow"); same("after reopening", [r[0] for r in a.read("A1:A3")], [10, 6, True]); same("formula text", a.one("A1", formulas=True), f + "(5)")
    a.run("selection.set", cell="C1"); a.text(f + "(7)"); a.key("Enter"); same("typed in the grid", a.one("C1"), 14); a.shot("5934")
def passed_by_name_5936(a):
    a.fill("A1", [[1, 2], [3, 4]]); a.set("D1", "=SUM(BYROW(A1:B2,MAX))"); a.set("D2", "=REDUCE(0,A1:B2,SUM)"); same("values", [r[0] for r in a.read("D1:D2")], [6, 10])
    p = a.save("eta.xlsx"); same("marked in the file", part(p, "xl/worksheets/sheet1.xml").count("_xleta."), 2); a.open(p); a.run("formulas.calculateNow")
    same("after reopening", [r[0] for r in a.read("D1:D2")], [6, 10]); same("text", a.one("D1", formulas=True), "=SUM(BYROW(A1:B2,MAX))"); a.shot("5936")
def together(a):
    a.fill("A1", [["Item", "Cost"], ["Food", 10], ["Food", 5], ["Rent", 7]]); a.set("E1", "=LAMBDA(r,[s],SUM(BYROW(r,MAX)))(B2:B4)"); a.run("data.subtotal", range="A1:B4", groupBy="A", columns=["B"]); before = a.read("A1:E8"); a.shot("together")
    p = a.save("together.xlsx"); a.open(p); a.run("formulas.calculateNow"); same("subtotals and formulas after reopening", a.read("A1:E8"), before)
    a.call("ui.ribbon", tab="Data"); a.run("view.theme", mode="dark"); time.sleep(0.6); a.shot("together-dark")
def number_print_5957(a):
    codes = ["_($* #,##0.00_)", "#,##0.00", "#,##0", "General"]; hashed = []
    for fit in (False, True):
        for i, code in enumerate(codes):
            cell = "ABCD"[i] + "1"; a.set(cell, "1234.56"); a.run("home.numberFormat", range=cell, code=code)
        if fit: a.run("home.autofitColumnWidth", cols="A:D")
        time.sleep(0.5); p = os.path.join(out, f"numbers-{'fit' if fit else 'typed'}.pdf"); a.run("file.exportPdf", path=p); n = open(p, "rb").read().count(b"(##")
        print("      widths", [round(a.call("engine.execute", command="cell.get", params={"cell": c + "1"}).get("width", 0)) for c in "ABCD"], re.findall(rb"\((?:[^()\\]|\\.)*\) Tj", open(p, "rb").read())); print("     ", "autofit" if fit else "typed", "shown", a.read("A1:D1", formatted=True), "printed as hashes:", n, flush=True); a.shot("5957-" + ("fit" if fit else "typed")); hashed.append(n)
    same("no number prints as hashes", hashed, [0, 0])
def status_bar_5958(a):
    a.fill("A1", [[1], [2], [8]]); a.run("selection.set", range="A1:A3"); time.sleep(0.5); a.shot("5958")
def narrow_matrix(a):
    for n in ("1234", "1234.5", "1234.56", "12345", "123456", "1234567", "12345.67"):
        for code in ("#,##0", "#,##0.00", "_($* #,##0.00_)"):
            row = []
            for order in ("typed", "fit"):
                a.run("file.new"); a.set("A1", n); a.run("home.numberFormat", range="A1", code=code)
                if order == "fit": a.run("home.autofitColumnWidth", cols="A:A")
                time.sleep(0.25); p = os.path.join(out, "m.pdf"); a.run("file.exportPdf", path=p); row.append(b"".join(re.findall(rb"(\((?:[^()\\]|\\.)*\) Tj|<[0-9A-F]+> Tj)", open(p, "rb").read())).replace(b" Tj", b"").replace(b"<202F>", b"~").decode("latin1"))
                a.run("file.close", force=True, document=True)
            print("     ", n, code, row, flush=True)
def fitted_matrix_5964(a):
    cells = [("1234.56", "#,##0.00"), ("1111111.11", "$#,##0.00"), ("11111111", "#,##0"), ("-1234.5", "#,##0.00_);[Red](#,##0.00)"), ("0.125", "0.00%"), ("1.1111", "0.00%"), ("46363", "mm/dd/yyyy"), ("46363", "dddd, mmmm d, yyyy"), ("0.000123", "0.00E+00"), ("1234.5", "_($* #,##0.00_)"), ("1234567890", "General"), ("5", "0%")]
    names = [chr(65 + i) for i in range(len(cells))]; bad = []; ran = 0
    for font in ("Calibri", "Liberation Sans", "Liberation Serif", "Courier New", "Arial"):
        for size in (8, 11, 14, 24, 36):
            for style in ("plain", "bold", "italic", "indent"):
                a.run("file.new"); rng = f"A1:{names[-1]}1"
                for n, (v, code) in zip(names, cells): a.set(n + "1", v); a.run("home.numberFormat", range=n + "1", code=code)
                a.run("home.fontName", range=rng, name=font); a.run("home.fontSize", range=rng, size=size)
                if style in ("bold", "italic"): a.run("home." + style, range=rng, on=True)
                if style == "indent": a.run("home.increaseIndent", range=rng)
                time.sleep(0.05); a.run("home.autofitColumnWidth", cols=f"A:{names[-1]}"); p = os.path.join(out, "f.pdf"); a.run("file.exportPdf", path=p)
                shown = [re.sub(rb"\\([0-7]{3})", lambda m: bytes([int(m[1], 8)]), t).decode("cp1252").replace("\xa0", " ").replace("\\(", "(").replace("\\)", ")").strip() for t in re.findall(rb"\(((?:[^()\\]|\\.)*)\) Tj", open(p, "rb").read())]
                for (v, code), want in zip(cells, a.read(rng, formatted=True)[0]):
                    ran += 1
                    if re.sub(r"\s", "", str(want)) not in [re.sub(r"\s", "", t) for t in shown]: bad.append((font, size, style, want))
                a.run("file.close", force=True, document=True)
    print("      ran", ran, "missing", len(bad), bad[:25], flush=True); same("every fitted number prints in full", len(bad), 0)
def value(a, key): return (a.call("ui.inspect").get("dialog") or {}).get("values", {}).get(key)
def advanced_filter_5959(a):
    a.fill("A2", [["Name", "Qty"], ["Ann", 1], ["Bob", 2], ["Ann", 3]]); a.fill("D2", [["Name"], ["Ann"]]); a.run("selection.set", range="H9")
    a.call("ui.dialog", name="advancedFilter"); a.call("ui.dialog.set", field="range", value=""); time.sleep(0.8); a.shot("5959-open")
    a.call("ui.cell.drag", **{"from": "A2", "to": "B5"}); time.sleep(0.8); a.shot("5959-picked"); same("List range from the sheet", value(a, "range"), "$A$2:$B$5")
    a.call("ui.dialog.set", field="criteria", value="D2:D3"); a.call("ui.dialog.confirm"); time.sleep(0.5); same("dialog closed", a.call("ui.inspect").get("dialog"), None)
    a.set("F1", "=SUBTOTAL(109,B3:B5)"); same("filtered", a.one("F1"), 4); a.shot("5959-filtered")
def hidden_differences_5932(a):
    a.set("A1", "=1+1"); a.set("A2", "=2"); a.set("A3", "=3"); a.run("home.formatCells", range="A1:A3", style={"protection": {"locked": True, "hidden": True}})
    for protect, want in ((False, "A2:A3"), (True, "A3")):
        if protect: a.run("review.protectSheet")
        a.run("selection.set", range="A1:A3", active="A1"); a.run("edit.goToSpecial", kind="columnDifferences"); same(f"protected {protect}", a.active()["selection"], want)
def grip_drags_5972(a):
    rows = [["Name", 1], ["Ann", 2], ["Bob", 3], ["Cid", 100], ["Dan", 200]]
    a.fill("A2", rows); a.run("selection.set", range="H9"); a.call("ui.dialog", name="advancedFilter"); a.call("ui.dialog.set", field="range", value=""); time.sleep(0.8)
    left, top = a.call("ui.inspect")["grid"][:2]; a.call("ui.cell.drag", **{"from": "A2", "to": "B4"}); time.sleep(0.6); same("picked", value(a, "range"), "$A$2:$B$4")
    a.shot("5972-picking"); a.call("ui.drag", x=left + 127, y=top + 79, toX=left + 100, toY=top + 110); time.sleep(0.8); a.shot("5972-corner-dragged")
    same("cells after dragging the corner", a.read("A2:B6"), rows); print("     box", value(a, "range"))
    a.call("ui.cell.drag", **{"from": "A2", "to": "B4"}); time.sleep(0.6); a.call("ui.drag", x=left + 60, y=top + 21, toX=left + 300, toY=top + 30); time.sleep(0.8)
    same("cells after dragging the border", a.read("A2:B6"), rows); print("     box", value(a, "range"))
    a.call("ui.click", x=left + 96, y=top - 8); time.sleep(0.6); a.call("ui.drag", x=left + 96, y=top - 8, toX=left + 290, toY=top - 8); time.sleep(0.8)
    same("cells after dragging the column header", a.read("A2:B6"), rows); print("     box", value(a, "range"))
    a.call("ui.dialog.cancel"); time.sleep(0.4); a.run("selection.set", range="B2:B4"); time.sleep(0.4); a.shot("5972-closed")
    a.call("ui.drag", x=left + 128, y=top + 80, toX=left + 100, toY=top + 110); time.sleep(0.8); same("the corner fills again without the dialog", a.read("B2:B6"), [[1], [2], [3], [4], [5]])
def grip_drags_main_5972(a):
    rows = [["Name", 1], ["Ann", 2], ["Bob", 3], ["Cid", 100], ["Dan", 200]]
    a.fill("A2", rows); a.run("selection.set", range="H9"); a.call("ui.dialog", name="removeDuplicates"); a.call("ui.dialog.set", field="range", value=""); time.sleep(0.8)
    left, top = a.call("ui.inspect")["grid"][:2]; a.call("ui.cell.drag", **{"from": "A2", "to": "B4"}); time.sleep(0.6); same("picked", value(a, "range"), "$A$2:$B$4")
    a.shot("5972-main-picking"); a.call("ui.drag", x=left + 127, y=top + 79, toX=left + 100, toY=top + 110); time.sleep(0.8)
    same("cells after dragging the corner", a.read("A2:B6"), rows)
    a.call("ui.dialog.cancel"); time.sleep(0.4); a.run("selection.set", range="B2:B4"); time.sleep(0.4); a.shot("5972-main-closed")
    a.call("ui.drag", x=left + 128, y=top + 80, toX=left + 100, toY=top + 110); time.sleep(0.8); same("the corner fills again without the dialog", a.read("B2:B6"), [[1], [2], [3], [4], [5]])
def formula_rule_5972(a):
    rows = [["Name", 1], ["Ann", 2], ["Bob", 3], ["Cid", 100], ["Dan", 200]]
    a.fill("A2", rows); a.run("selection.set", range="B2:B4"); a.call("ui.dialog", name="newFormattingRule", ruleType="formula"); time.sleep(0.8)
    left, top = a.call("ui.inspect")["grid"][:2]; a.shot("5972-rule-open")
    for _ in range(2): a.call("ui.click", x=left + 127, y=top + 79)
    time.sleep(0.8); a.shot("5972-rule-corner"); same("cells after a double-click on the corner", a.read("A2:B6"), rows); print("     box", value(a, "formula"))
    a.run("selection.set", range="B:B"); time.sleep(0.4); a.call("ui.drag", x=left + 96, y=top - 8, toX=left + 290, toY=top - 8); time.sleep(0.8); a.shot("5972-rule-column")
    same("cells after dragging the column header", a.read("A2:B6"), rows)
def eyedropper_4756(a):
    menu = {"fill": (317, 117, 360, 414), "font": (357, 117, 400, 414)}
    def arm(which): x, y, ix, iy = menu[which]; a.call("ui.click", x=x, y=y); time.sleep(0.8); a.call("ui.click", x=ix, y=iy); time.sleep(0.8)
    def pick(cell): a.call("ui.cell.click", cell=cell); time.sleep(0.8)
    def colors(cell): s = a.run("cell.get", cell=cell)["style"]; return s["fill"]["fg"], s["font"]["color"], s["font"]["bold"], s["font"]["italic"]
    a.fill("A2", [["Red", -5], ["Green", 7]]); a.run("home.fillColor", range="A2", color="#C00000"); a.run("home.bold", range="A2", on=True); a.run("home.numberFormat", range="B2", code="0;[Red]-0")
    a.run("home.italic", range="D4", on=True); a.run("insert.shape", kind="rectangle", at="G4", width=150, height=80); a.run("selection.set", range="D4:E6"); time.sleep(0.5)
    arm("fill"); a.shot("4756-armed"); pick("G6"); same("a cell under a shape is not picked", colors("D4"), ("Auto", "Auto", False, True))
    pick("A2"); a.shot("4756-filled"); same("fill only", colors("D4"), ({"Rgb": 0xC00000}, "Auto", False, True)); same("selection stays", a.active()["selection"], "D4:E6")
    arm("font"); pick("B2"); same("text color only", colors("D4"), ({"Rgb": 0xC00000}, {"Rgb": 0xFF0000}, False, True))
    arm("fill"); a.key("Escape"); pick("A3"); same("Escape cancels", a.active()["selection"], "A3"); same("nothing picked", colors("D4")[0], {"Rgb": 0xC00000})
def refused_entry_3875(a):
    def entry(): i = a.call("ui.inspect"); return (i.get("editor") or {}).get("text"), bool(i.get("message"))
    for commit in ("Enter", "Tab", "ArrowDown"):
        a.run("selection.set", range="C3"); a.text("=85,25"); a.key(commit); same(commit + " is refused", entry(), ("=85,25", True)); a.key("Enter")
        for arrow in ("ArrowLeft", "ArrowRight", "ArrowUp", "ArrowDown"): a.key(arrow); same(arrow + " stays in the entry", entry(), ("=85,25", False))
        a.shot("3875-after-arrows"); a.key("ArrowLeft"); a.key("ArrowLeft"); a.key("Backspace"); a.text("+"); a.key("Enter"); same("fixed from the keyboard", (entry()[0], a.one("C3")), (None, 110)); a.run("cell.set", cell="C3", input="")
    a.run("selection.set", range="C3"); a.text("7"); a.key("ArrowDown"); same("an arrow still enters a new entry", (a.one("C3"), a.active()["selection"]), (7, "C4"))
def symbol_fonts_5401(a):
    rows = [("A2", "PPO", "Wingdings 2"), ("A3", "\u00fc\u00fb\u00fe", "Wingdings"), ("A4", "aar", "Webdings"), ("A5", "abS", "Symbol"), ("A6", "PPO", "Arial")]
    a.set("A1", "ticks"); a.run("home.fontSize", range="A2:B6", size=20)
    for cell, text, font in rows: a.set(cell, text); a.run("home.fontName", range=cell, name=font); a.set("B" + cell[1:], font)
    time.sleep(25 if os.environ.get("GRIDCRAFT_TEST_SCAN") else 0); a.run("cell.set", cell="B1", input="font"); time.sleep(2)  # the font scan
    a.run("home.autofitColumnWidth", cols="A:B"); a.run("selection.set", range="D9"); time.sleep(1.5); a.shot("5401-symbols")
    same("text kept", [a.one(c) for c, _, _ in rows], [t for _, t, _ in rows]); same("fonts kept", [a.run("cell.get", cell=c)["style"]["font"]["name"] for c, _, _ in rows], [f for _, _, f in rows])
def table_names_5602(a):
    def ed(): e = a.call("ui.inspect").get("editor") or {}; return e.get("text")
    a.run("range.setValues", range="A1", values=[["Amount", "Unit Price", "[Net] #1"], [10, 2, 1], [20, 3, 1]]); a.run("insert.table", range="A1:C3", name="Table1", header=True); a.run("home.autofitColumnWidth", cols="A:C")
    a.run("selection.set", range="E5"); a.text("="); a.text("SUM("); a.text("tab"); a.shot("5602-table"); a.key("Tab"); same("table name", ed(), "=SUM(Table1")
    a.text("["); a.shot("5602-columns"); a.key("ArrowDown"); a.key("Tab"); same("column", ed(), "=SUM(Table1[Unit Price"); a.text("])"); a.key("Enter"); same("result", a.one("E5"), 5)
    a.run("selection.set", range="E6"); a.text("="); a.text("SUM(Table1["); a.text("'[n"); a.key("Tab"); same("escaped name", ed(), "=SUM(Table1['[Net'] '#1"); a.text("])"); a.key("Enter"); same("escaped result", a.one("E6"), 2)
    a.run("selection.set", range="E2"); a.text("="); a.text("Table1[@"); a.text("u"); a.key("Tab"); same("this row", ed(), "=Table1[@[Unit Price]"); a.text("]"); a.key("Enter"); same("this row result", a.one("E2"), 2)
    a.run("selection.set", range="E8"); a.text("="); a.text("t")
    for _ in range(3): a.key("ArrowDown")
    a.shot("5602-long-list"); a.key("Escape"); a.text("able1["); a.key("Tab"); same("a new list starts at the first name", ed(), "=table1[Amount"); a.key("Escape"); a.key("Escape")
    a.run("selection.set", range="E7"); a.text("="); a.text("s"); a.shot("5602-functions"); a.text("um"); a.key("Tab"); same("a function still gets its parenthesis", ed(), "=SUM("); a.key("Escape"); a.key("Escape")
def foreign_totals_5905(a):
    for names in (("a Ergebnis", "b Ergebnis", "Gesamtergebnis"), ("Total a", "Total b", "Total g\u00e9n\u00e9ral")):
        a.run("file.new"); time.sleep(1); a.fill("A1", [["Item", "Cost"], ["a", 10], ["a", 5], ["b", 7]]); a.run("data.subtotal", range="A1:B4", groupBy="A", columns=["B"])
        for cell, name in zip(("A4", "A6", "A7"), names): a.set(cell, name)
        a.run("selection.set", cell="A2"); before = a.read("A1:B9"); pass
        error = a.fails("data.subtotal", groupBy="A", function="sum", columns=["B"]); same("refused, naming the row: " + str(error)[:120], "row 4 holds an earlier subtotal" in str(error), True); same("cells unchanged", a.read("A1:B9"), before)
def eyedropper_locked_4756(a):
    def on(): return "ropper" in json.dumps(a.call("ui.inspect"))
    a.fill("A2", [["Red"]]); a.run("home.fillColor", range="A2", color="#C00000"); a.run("review.protectSheet", formatCells=True); a.run("selection.set", range="D4")
    a.run("ui.eyedropper", color="fill"); time.sleep(0.6); a.text("x"); time.sleep(0.4); a.shot("4756-locked"); a.key("Enter"); a.call("ui.cell.click", cell="A2"); time.sleep(0.8)
    same("typing cancelled the pick", (a.active()["selection"], a.run("cell.get", cell="D4")["style"]["fill"]["fg"], a.one("D4")), ("A2", "Auto", None))
    a.run("selection.set", range="D4"); a.run("ui.eyedropper", color="fill"); time.sleep(0.6); a.call("ui.cell.click", cell="A2"); time.sleep(0.8); same("without typing it picks", a.run("cell.get", cell="D4")["style"]["fill"]["fg"], {"Rgb": 0xC00000})
def table_escaped_5602(a):
    def ed(): return (a.call("ui.inspect").get("editor") or {}).get("text")
    a.fill("A1", [["Amount", "Unit Price", "[Net] #1"], [10, 2, 1], [20, 3, 1]]); a.run("insert.table", range="A1:C3", name="Table1", header=True); a.run("selection.set", range="E5")
    a.text("="); a.text("SUM(Table1[['[#1]:["); a.shot("5602-escaped"); a.key("Tab"); same("columns offered after an escaped bracket and #", ed(), "=SUM(Table1[['[#1]:[Amount"); a.key("Escape"); a.key("Escape")
def quarters(name, width, height):
    """A PNG with a red, green, blue and yellow quarter, like a photo in size only."""
    import struct, zlib
    def rows(left, right): return (b"\0" + bytes(left) * (width // 2) + bytes(right) * (width - width // 2)) * (height // 2)
    def chunk(kind, data): return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))
    raw = rows((220, 30, 30), (30, 160, 60)) + rows((40, 70, 220), (240, 200, 30)); p = os.path.join(out, name)
    with open(p, "wb") as f: f.write(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height // 2 * 2, 8, 2, 0, 0, 0)) + chunk(b"IDAT", zlib.compress(raw, 6)) + chunk(b"IEND", b""))
    return p
def large_photo_5906(a):
    a.run("home.columnWidth", cols="B:B", width=60); a.run("home.rowHeight", rows="2:2", height=300)
    for size in ((8192, 1952), (1952, 8192), (4608, 3456)):  # one at a time: the picture cache holds 64 MB
        p = quarters("photo-%dx%d.png" % size, *size); a.run("insert.picture", path=p, placement="cell", at="B2", alt="photo"); time.sleep(3)
        a.shot("5906-%dx%d" % size); same(f"the app goes on after a {size[0]} x {size[1]} photo", (a.p.poll(), a.one("A1")), (None, None))
    a.run("insert.picture", path=os.path.join(out, "photo-4608x3456.png"), at="D2"); time.sleep(3); a.shot("5906-photos")
    book = a.save("photos.xlsx"); a.open(book); time.sleep(3); a.shot("5906-reopened"); same("still running after reopening the file", a.p.poll(), None)
    print("     errors in the log:", [l[:200] for l in open(os.path.join(out, "stderr.log")) if re.search(r"panic|wgpu|texture", l, re.I)][:5], flush=True)
TESTS = [grip_drags_main_5972, formula_rule_5972, large_photo_5906, foreign_totals_5905, eyedropper_locked_4756, table_escaped_5602, table_names_5602, symbol_fonts_5401, refused_entry_3875, eyedropper_4756, grip_drags_5972, advanced_filter_5959, hidden_differences_5932, fitted_matrix_5964, narrow_matrix, number_print_5957, status_bar_5958, accounting_print_5797, table_funnel_5806, clear_advanced_5896, ods_sheet_5897, phonetic_5899, quoted_list_5900, subtotal_5905, differences_5932, enter_after_close_5933, optional_lambda_5934, passed_by_name_5936, together]
print("=====", label); failed = []
for t in TESTS:
    if only and not any(o in t.__name__ for o in only): continue
    print("---", t.__name__, flush=True); a = App()
    try:
        t(a)
        if a.p.poll() is not None: raise AssertionError("the app ended")
    except Exception as e: failed.append(t.__name__); print("     FAILED", repr(e)[:600], flush=True)
    finally: a.end()
print("RESULT", "all passed" if not failed else f"failed: {failed}")
