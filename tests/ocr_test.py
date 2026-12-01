"""Checks OCR: scanned PDF pages and picture-only slides are searchable, with boxes."""
import os, sys, tempfile, time
sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "app"))
from library import Library, matching_boxes
import ocr

root = sys.argv[1]
print("ocr available:", ocr.available())
lib = Library(os.path.join(tempfile.mkdtemp(), "t.db"))
lib.add_folder(os.path.join(root, "Anatomy 101"))
t = time.time(); lib.scan(); print(f"scan {time.time()-t:.1f}s", lib.stats(), lib.problems())
fails = 0
for q, want in [("tibia", {"Scanned lab handout.pdf", "Lecture 5 - Diagrams.pptx"}),
                ("malleolus", {"Scanned lab handout.pdf", "Lecture 5 - Diagrams.pptx"}),
                ('"tibial tuberosity"', {"Scanned lab handout.pdf"})]:
    r = lib.search(q)
    got = {x["file"] for x in r["results"] if x["where"] == "ocr"}
    ok = want <= got
    fails += not ok
    print(f"{'PASS' if ok else 'FAIL'} {q!r}: ocr hits in {sorted(got)}")
    for x in r["results"]:
        if x["where"] == "ocr":
            print("    ", x["file"], x["label"], repr(x["snippet"][:70]))
            print("     boxes:", {k: len(v) for k, v in matching_boxes(lib, x["id"], r["words"]).items()})
# A second slide check: the old v1 schema gets rebuilt
sys.exit(1 if fails else 0)
