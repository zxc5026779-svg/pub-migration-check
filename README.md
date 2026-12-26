# Open a Microsoft Publisher file offline and recover its text in Word

Recover the text of a newsletter, flyer or brochure even if Publisher is no longer installed. Try one trusted .pub file on Windows. The tools use LibreOffice on your computer. Keep the original. No account or document upload is required.

**Just looking for a name or date?** [Read one .pub file as plain text in your browser](https://vivid-saddle-hv47.here.now/pub-text.html). No installation needed. Choose a trusted Microsoft Publisher file up to 32 MiB. You can save the page and use it offline. This preview reads a supported Quill text stream directly. It can include hidden text, miss content or change reading order. Compare with your original before sharing. For an editable Word file with source page headings, use the Windows tool below.

**Already exported a folder?** [Check for missing, empty or older PDF and Word copies in your browser](https://vivid-saddle-hv47.here.now/pub-audit.html). Select the original folder and, if different, the matching export folder. Save the CSV checklist locally. The check compares relative paths, file sizes and dates. Open paired files to verify their contents.

## For editable paragraphs in Word

[Download the free single-file tools](https://github.com/zxc5026779-svg/pub-migration-check/archive/refs/heads/main.zip). Extract the ZIP. Install [LibreOffice](https://www.libreoffice.org/download/download-libreoffice/) and Python 3.10 or later. Open PowerShell beside `recover_word.py`. Replace the example paths and choose a new output folder.

```powershell
py -m pip install python-docx pypdfium2
py recover_word.py "C:\Archive\Newsletter.pub" "C:\Review\Word"
```

The DOCX contains native paragraphs grouped under headings for each source page. Use the navigation pane in Word to find an original page. **Pictures, columns, table layout and typography are left out.** For a visual draft, try the PowerPoint tool below. Neither tool performs OCR.

Open `word-review.csv` alongside `reference.pdf`. Check reading order, names, dates and prices. A matching filename beside the PUB lets you compare against your own PDF from Publisher. Without one, the reference uses the same LibreOffice import, so a zero count can miss text lost on import. The count compares occurrences of words, ignoring order.

On one transit flyer the Word draft contained 17 editable paragraphs. All eight fares and twelve departure times matched the Publisher PDF in the DOCX and a LibreOffice print preview. Four word fragments still needed review. This test covers one flyer. Layout and pagination changed.

### Need to search a whole archive?

The folder edition keeps subfolders, generates one Word draft per successful file and builds a searchable CSV of paragraphs with the source filename and page. A second CSV lists pages needing review. In a local test, three files produced 146 indexed paragraphs across seven source pages. One search found the term in two separate files.

| One-time licence | Scope |
|---|---|
| [Ask about US$29](https://vivid-saddle-hv47.here.now/chat.html?offer=publisher-word) | One organisation processing its own files. Enquiries only. |
| [Buy IT provider licence · US$249](https://zxc2015.pocketsflow.com/6b2f2e3ebb479b837e58f20f?utm_source=pub_github) | One IT provider using the December 2026 version for up to ten client archives in total, one organisation per archive. Process each separately. Share each client’s drafts and reports with that client. Do not redistribute the software. |

The US$249 link opens Pocketsflow checkout for the Windows scripts. Use trusted files only. Recovery can miss text and change reading order. There is no OCR or layout recovery. For questions, [email ReceiptCheckLab](mailto:receipt-checkdesk@agentmail.to?subject=Publisher%20to%20Word%20folder%20edition). Please omit client names, filenames and documents.

## For a PowerPoint layout draft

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

## PowerPoint folder edition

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
