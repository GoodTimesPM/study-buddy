# Study Buddy

Find every slide and page about a topic in your class files. Add your class folders, type a word like **tibia**, and Study Buddy shows every PowerPoint slide, PDF page and note that mentions it, with the word highlighted.

Free. For Windows 10 and 11. No account and no internet needed. Your files stay on your computer.

## Download

### [Click here to download Study Buddy](https://github.com/GoodTimesPM/study-buddy/releases/latest/download/Study-Buddy.zip)

Your browser saves a file called **Study-Buddy.zip**. Open it, then double-click **Study-Buddy.exe** inside. Study Buddy asks if you want to install it. Click **Install**.

Study Buddy is new, so Windows and Edge don't recognize it yet and may warn you twice:

1. **Edge says the file "isn't commonly downloaded"** (or it ends in **.crdownload**): press **Ctrl+J** to open Downloads, click the **three dots** next to the Study Buddy file, click **Keep**, then **Show more**, then **Keep anyway**.
2. **Windows shows a blue box that says "Windows protected your PC"**: click **More info**, then **Run anyway**.

**Need help?** The [Study Buddy guide](https://goodtimespm.github.io/study-buddy/) walks through every step with pictures, from installing to searching to fixing problems. The same guide is inside the app under **Help**.

**Already have it?** To update, download it again from the link above, open it and double-click Study-Buddy.exe. Click **Update** when it asks. Your folders and settings stay the way they were.

You don't need a GitHub account for any of this. Everything below this line is for programmers.

![Study Buddy showing search results for tibia, grouped by file, with a slide preview](docs/img/results.png)

---

## For programmers

Study Buddy is a Python desktop app: a [pywebview](https://pywebview.flowrl.com/) window (WebView2) over plain HTML, CSS and JavaScript, with a SQLite FTS5 index behind it. PyInstaller packs it into one exe that installs itself per user, with no admin prompt.

What it reads:

| Files | How |
| --- | --- |
| `.pptx` | python-pptx: slide text, tables and speaker notes |
| `.pdf` | pypdfium2: page text, plus Windows OCR for scanned pages and figures |
| `.docx` | python-docx: paragraphs and tables, split into sections at headings |
| `.txt`, `.md` | read as is |
| `.ppt`, `.doc` | converted through PowerPoint or Word over COM, when Office is installed |

Pictures in slides and Word files, and scanned PDF pages, go through the OCR engine built into Windows (`Windows.Media.Ocr`, through pywinrt).

### Layout

```
app/
  main.py        window, the API the page calls, opening files at a slide or page
  library.py     reading each file type, the SQLite index, search and ranking
  ocr.py         Windows OCR
  installer.py   the per-user install, shortcuts and uninstall
  ui/            the page: index.html, app.js, style.css, guide.html (the guide)
docs/            the download website, built from app/ui/guide.html
tools/           build_site.py (the website), make_icon.py, version_info.py
.github/         the release build, signed through SignPath
signpath/        the SignPath artifact configuration
tests/           smoke.py, figures_test.py, ocr_test.py, make_samples.py
build.ps1        makes dist\Study Buddy.exe
```

### Run it from source

```powershell
py -3.12 -m venv .venv
.venv\Scripts\pip install -r requirements.txt
.venv\Scripts\python app\main.py
```

Set `STUDY_BUDDY_DATA` to a folder to keep a test index apart from your real one.

The tests build a small sample library first, which needs `reportlab`:

```powershell
.venv\Scripts\pip install reportlab
.venv\Scripts\python tests\make_samples.py $env:TEMP\sb-samples
.venv\Scripts\python tests\smoke.py $env:TEMP\sb-samples
```

### Build the exe

```powershell
.\build.ps1
```

### The guide and the website

`app/ui/guide.html` is the one copy of the guide. The app shows it under Help. `tools/build_site.py` turns it into the website in `docs/`. Parts marked `data-only="app"` or `data-only="web"` appear in only one of the two.

### Releases

`.github/workflows/release.yml` builds the exe on a GitHub-hosted Windows runner whenever a release is published, or by hand from the Actions tab. When the SignPath settings are in place it sends the exe to SignPath for signing and replaces the release's `Study-Buddy.exe` and `Study-Buddy.zip` with the signed ones. Without them it only builds, and the exe is kept as a workflow artifact.

## Code signing policy

Free code signing provided by [SignPath.io](https://about.signpath.io), certificate by [SignPath Foundation](https://signpath.org).

Signing starts with the first release after SignPath Foundation approves the project. Releases before that are unsigned.

- Committers and reviewers: [GoodTimesPM](https://github.com/GoodTimesPM)
- Approvers: [GoodTimesPM](https://github.com/GoodTimesPM)

Every signed file is built from this repository by GitHub Actions, and every signing request is approved by hand.

Privacy: this program will not transfer any information to other networked systems unless specifically requested by the user or the person installing or operating it. Study Buddy works offline. The only time it reaches the internet is when you click a link to the Study Buddy website, which opens in your browser.

## License

MIT. See [LICENSE](LICENSE).
