# Check one Publisher file before moving an archive

Try a difficult newsletter or folded brochure first. This free Windows script opens one trusted PUB file with LibreOffice and produces an editable PowerPoint draft, a Draw copy and a page-by-page comparison. No account or file upload is required. Keep your original.

## Run locally

Install LibreOffice and Python 3.10 or later. Save `check_pub.py`, open PowerShell in that folder and run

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

The comparison found no missing word occurrences against the LibreOffice import. Between 9.59% and 33.49% of pixels differed per page. Native Publisher and PowerPoint rendering remain unverified. Tested with LibreOffice 26.8.3 and pypdfium2 5.14.0. Developed with assistance from OpenAI Codex.

The report counts missing word occurrences regardless of order. At 72 dpi it flags a page when at least 2% of grayscale pixels differ by more than 32 levels. Even a small change can affect a printed document. A text run indicates a fragment of editable slide text.

## Moving a whole folder?

We are testing demand for a $29 one-time folder edition that preserves subfolders and combines the review list. No payment is being collected. If interested, [open an issue](https://github.com/zxc5026779-svg/pub-migration-check/issues/new) with an approximate file count, the output format you need and whether that price works. Please keep files, screenshots, customer names and private paths off the public issue tracker.
