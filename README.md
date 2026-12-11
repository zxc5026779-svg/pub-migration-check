# Check one Publisher file before moving an archive

Try a difficult newsletter or folded brochure first. This free Windows script opens one trusted PUB file with LibreOffice and produces an editable PowerPoint draft, a Draw copy and a page-by-page comparison. No account or file upload is required. Keep your original.

## Run locally

[Download the free trial ZIP](https://github.com/zxc5026779-svg/pub-migration-check/archive/refs/heads/main.zip), extract it and open PowerShell beside `check_pub.py`. Install LibreOffice if needed. The dependency download needs internet access. Conversion runs locally.

**Windows with LibreOffice 26.8.3** can use its bundled Python. For the default installation, run these commands in a fresh PowerShell window. Replace the last two paths with your input file and a new output folder.

```powershell
$office = "$env:ProgramFiles\LibreOffice\program"
& "$office\python.exe" -m pip install --only-binary=:all: --target .\pub-deps pypdfium2==5.14.0
$env:PYTHONPATH = (Resolve-Path .\pub-deps).Path
& "$office\python.exe" .\check_pub.py "C:\Archive\Newsletter.pub" "C:\Review\First"
```

Close that window when done. The dependency stays in `pub-deps` for future runs. Skip the install line next time.

**Already have Python 3.10 or later?** Use this shorter route instead.

```powershell
py -m pip install pypdfium2
py check_pub.py "C:\Archive\Newsletter.pub" "C:\Review\First"
```

Choose a new output folder. To compare against a PDF you exported in Publisher, put it beside the PUB with the same base name. Confirm the PDF is the right edition. Without it, both sides depend on LibreOffice's import and can share the same omissions.

## Read the results

Start with `review.csv`. Compare `reference.pdf` and `converted.pdf` on the flagged pages. Check text wrapping, margins and fold lines in PowerPoint. If the layout shifted, try the FODG copy in LibreOffice Draw.

| Local test | Pages | Pages containing editable slide text | Pages flagged for layout |
|---|---:|---:|---:|
| Flyer | 1 | 1 | 1 |
| Brochure | 2 | 2 | 2 |
| Newsletter | 4 | 4 | 4 |

The comparison found no missing word occurrences against the LibreOffice import. Between 9.59% and 33.49% of pixels differed per page. These three comparisons used LibreOffice for both renders. Tested with LibreOffice 26.8.3 and pypdfium2 5.14.0. Developed with assistance from OpenAI Codex.

The report counts missing word occurrences regardless of order. At 72 dpi it flags a page when at least 2% of grayscale pixels differ by more than 32 levels. Even a small change can affect a printed document. A text run indicates a fragment of editable slide text.

## Moving a whole folder?

We are testing demand for a $29 one-time folder edition. It preserves subfolders, combines the review list and tries to correct line spacing. The script in this repository produces the unadjusted draft.

On the same seven pages, the folder prototype reduced the mean share of changed pixels from **20.01% to 15.30%**. The word check found no additional omissions. All seven pages still needed review. These are local comparisons with the LibreOffice import.

| Sample | Changed pixels per page, free script | Folder prototype |
|---|---|---|
| Flyer | 9.59% | 6.00% |
| Brochure | 20.99%, 19.53% | 18.21%, 12.79% |
| Newsletter | 10.41%, 33.49%, 18.32%, 27.73% | 6.84%, 27.45%, 13.00%, 22.80% |

### One flyer with a PDF from Publisher 2007

A public transit template included the original one-page PDF alongside the PUB. The free script flagged four word fragments and an 18.86% pixel difference. The four fragments belonged to two words split differently during extraction. The PDF text layer contained all eight prices. In the rendered preview, the bottom fares were hidden below the fare box.

The folder prototype recovered two fill colors and the fare column's right alignment. All eight prices were visible in its LibreOffice preview, with a 13.09% pixel difference from the original. The title, line breaks and timetable shading still needed review. PowerPoint itself has yet to be tested.

Would this save you time? [Share your file count, preferred output and whether $29 works](https://github.com/zxc5026779-svg/pub-migration-check/issues/new?title=Folder%20edition%20feedback&body=Approximate%20file%20count%3A%20%0APreferred%20output%3A%20%0AWould%20%2429%20work%3F%20%0AMain%20concern%3A%20). No payment is being collected. Please keep files, screenshots, customer names and private paths off the public issue tracker.
