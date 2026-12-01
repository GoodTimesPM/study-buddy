"""Checks OCR of figures on typed PDF pages, pictures in Word files, and the no-OCR path."""
import os, subprocess, sys, tempfile
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "app"))

root = sys.argv[1]
if len(sys.argv) > 2 and sys.argv[2] == "no-ocr":
    import ocr, library
    from library import Library
    lib = Library(os.path.join(tempfile.mkdtemp(), "t.db"))
    lib.add_folder(os.path.join(root, "Anatomy 101")); lib.scan()
    probs = {p["name"]: p["why"] for p in lib.problems()}
    print("no-ocr: available =", ocr.available())
    print("no-ocr: problems =", probs)
    ok = "Scanned lab handout.pdf" in probs and "Turn on text reading" in probs["Scanned lab handout.pdf"]
    # Now "install" OCR: the next scan must re-read the files read without it.
    del os.environ["STUDY_BUDDY_NO_OCR"]
    lib.scan()
    hits = [r for r in lib.search("malleolus")["results"] if r["where"] == "ocr"]
    print("after OCR turns on: re-read", lib.progress["total"], "files, ocr hits", len(hits), "problems", lib.problems())
    ok = ok and len(hits) >= 2 and not lib.problems()
    print("PASS" if ok else "FAIL", "no-OCR path"); sys.exit(0 if ok else 1)

from library import Library, matching_boxes
import main
lib = Library(os.path.join(tempfile.mkdtemp(), "t.db"))
for f in ("Anatomy 101", "Physiology"):
    lib.add_folder(os.path.join(root, f))
lib.scan()
fails = 0
for q, file, tag in [("popliteus", "Textbook Chapter 8.pdf", False), ("gastrocnemius", "Diagram study guide.docx", None)]:
    r = lib.search(q)
    hit = next((x for x in r["results"] if x["file"] == file and x["where"] == "ocr"), None)
    ok = hit is not None and (tag is None or hit["scanned"] == tag)
    if hit:
        prev = main.Api(lib).preview(hit["id"], r["words"])
        boxes = len(prev["boxes"]) if prev["kind"] == "pdf" else sum(len(p["boxes"]) for p in prev["pictures"])
        ok = ok and boxes >= 1
        print(f"  {file} {hit['label']} scanned={hit['scanned']} snippet={hit['snippet'][:50]!r} boxes={boxes} pictures={len(prev['pictures'])}")
    fails += not ok
    print("PASS" if ok else "FAIL", q)
# The small red icon on the figure page must not be read; typed text still found normally.
r = lib.search("posterior")
print("PASS" if r["results"] and r["results"][0]["where"] == "body" else "FAIL", "typed text on figure page")
# Fresh process with OCR off, for the no-OCR checks.
env = dict(os.environ, STUDY_BUDDY_NO_OCR="1")
rc = subprocess.call([sys.executable, __file__, root, "no-ocr"], env=env)
sys.exit(1 if fails or rc else 0)
