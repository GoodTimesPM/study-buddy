import os, sys, tempfile
sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "app"))
from library import Library
import main

root = sys.argv[1]
db = os.path.join(tempfile.mkdtemp(), "t.db")
lib = Library(db)
for f in ("Anatomy 101", "Physiology"):
    print(lib.add_folder(os.path.join(root, f)))
lib.scan()
print("stats", lib.stats(), "skipped", lib.progress["skipped"])
for q in ["tibia", "Tibia", '"rotator cuff"', "tibai", "cardiac output", "zzzz"]:
    r = lib.search(q)
    print(f"\n== {q!r}: total={r['total']} files={r['files']} suggestion={r['suggestion']}")
    for x in r["results"]:
        print("  ", x["file"], x["label"], x["where"], repr(x["snippet"][:80]))
r = lib.search("tibia", kind="pdf")
p = lib.part(r["results"][0]["id"])
out = main.render_pdf_page(p["path"], p["num"] - 1, ["tibia"])
print("\npdf preview bytes", len(out["image"]), "boxes", [[round(v,3) for v in b] for b in out["boxes"]])
# rescan with nothing changed should do no work
lib.scan(); print("rescan total", lib.progress["total"])
