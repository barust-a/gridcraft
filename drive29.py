# Usage: python3 drive29.py <gridcraft binary> <label> [test ...]   Needs drive5.py beside it and Pillow.
import os
source = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "drive5.py")).read()
exec(source[:source.index("def ods(")])
from PIL import Image, ImageChops
FOCUSED = {"GRIDCRAFT_TEST_FOCUSED": "1"}
def places(a):
    c = lambda cell: a.call("ui.cell.click", cell=cell); p, q = c("A1"), c("B2"); time.sleep(.5)
    return p["x"], p["y"], q["x"] - p["x"], q["y"] - p["y"]
def table(a): a.fill("A1", [["Item", "Jan", "Feb", "Mar", "Apr"], ["Tea", 3, 5, 2, 8], ["Coffee", 9, 4, 6, 1], ["Milk", 2, 7, 7, 3], ["Sugar", 5, 1, 8, 6]])
def sources(a, name):
    x = part(a.save(name + ".xlsx"), "xl/worksheets/sheet1.xml"); return dict((c, f.split("!")[-1]) for f, c in re.findall(r"<xm:f>([^<]*)</xm:f>\s*<xm:sqref>([^<]*)</xm:sqref>", x))
EACH = {"F2": "B2:E2", "F3": "B3:E3", "F4": "B4:E4", "F5": "B5:E5"}
def sparkline_pick_and_drag(a):
    table(a); x, y, w, h = places(a); a.run("selection.set", cell="F2"); a.call("ui.dialog", name="sparkline"); time.sleep(1)
    a.call("ui.cell.drag", **{"from": "B2", "to": "E2"}); time.sleep(1); a.shot("3094-pick"); same("Data Range picked", a.call("ui.inspect")["dialog"]["values"]["range"], "B2:E2")
    a.call("ui.dialog.confirm"); a.run("selection.set", cell="F2"); time.sleep(.6)
    a.call("ui.drag", x=x + 5.5 * w - 1, y=y + 1.5 * h - 1, toX=x + 5 * w, toY=y + 4 * h); time.sleep(1.5); a.shot("3094-filled"); same("each row has its own data", sources(a, "filled"), EACH)
def sparkline_copy_and_undo(a):
    table(a); a.run("insert.sparkline", range="B2:E2", location="F2"); a.run("selection.set", cell="F2"); a.run("edit.copy"); a.run("selection.set", range="F3:F5"); a.run("edit.paste"); a.shot("3094-pasted")
    same("pasted", sources(a, "pasted"), EACH); a.run("edit.undo"); same("undo", sources(a, "undone"), {"F2": "B2:E2"})
    p = os.path.join(out, "pasted.xlsx"); a.open(p); same("after reopening", sources(a, "again"), EACH)
def header_menu(a):
    table(a); x, y, w, h = places(a); a.call("ui.move", x=x, y=y + 9 * h); time.sleep(1); a.shot("3482-before")
    a.call("ui.click", x=x + w, y=y - h, button="right"); time.sleep(1.5); a.shot("3482-menu")
    b, m = (Image.open(os.path.join(out, f"3482-{n}.png")).convert("RGB") for n in ("before", "menu")); s = m.width / a.call("ui.inspect").get("size", [m.width])[0] if "size" in a.call("ui.inspect") else 1
    box = tuple(int(v * s) for v in (x + w + 20, y + 5 * h, x + w + 120, y + 14 * h)); changed = sum(1 for v in ImageChops.difference(b.crop(box), m.crop(box)).tobytes() if v > 40) // 3; print("     changed pixels", changed); same("the menu is open", changed > 1000, True)
CHECKS = [(sparkline_pick_and_drag, FOCUSED), (sparkline_copy_and_undo, FOCUSED), (header_menu, {}), (header_menu, FOCUSED)]
failed = 0
for t, env in CHECKS:
    if only and t.__name__ not in only: continue
    print("---", t.__name__, "active window" if env else "inactive window", flush=True); a = App(env)
    try: t(a); print("PASS", flush=True)
    except (Exception, SystemExit) as e: failed += 1; print("FAILED", repr(e)[:400], flush=True)
    finally: a.end()
print("failed:", failed)
