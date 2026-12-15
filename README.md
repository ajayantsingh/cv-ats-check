# cv-ats-check

A free, offline pre-send check for job seekers. Give it your CV and a job description (JD) and it tells you,
before you hit Send, whether the CV is likely to get through an applicant tracking system (ATS).

Nothing is uploaded anywhere. It runs on your own machine.

## What it checks

- **Keyword match**: how many of the JD's key terms appear in your CV. Common variants count as one term
  (for example L&D, Learning and Development, and training and development).
- **Missing keywords**: what the JD uses that your CV doesn't. Add one only if it is true for you.
- **Knock-out risks**: experience range, MBA or post-graduate requirements, certifications, and industries
  your CV doesn't show.
- **Stretch flags**: JD asks that your CV may not prove (P&L ownership, CMMI or Six Sigma, board exposure,
  team size, named platforms).
- **Title match**: whether the JD's title words appear near the top of your CV.
- **Format**: tables, images, text in headers, unusual fonts, missing sections, contact details,
  date format, and page count.
- **Location**: whether your CV mentions the job's city (`--location`).

Total experience is worked out from the date ranges on your CV (overlaps merged, gaps not counted).
Use `--years` to override it.

## Two ways to use it

- **Browser version** (`index.html`): open the file in any browser, or host it for free (see below). Paste or upload
  your CV (.docx, .pdf, .txt) and the job description, then press Check. It runs entirely in the page, so nothing is
  uploaded. It loads three small libraries from a CDN (mammoth, JSZip, pdf.js) to read .docx and .pdf files.
  Pasting text needs no libraries. It works on phones.
- **Command line** (`ats_check.py`): the same checks as a Python script. It can also count pages in a .docx.

## Host it free on GitHub Pages

1. Push this folder to a GitHub repository.
2. In the repository, open Settings, then Pages. Under "Build and deployment" choose "Deploy from a branch",
   pick the `main` branch and the `/ (root)` folder, and save.
3. After a minute the tool is live at `https://YOUR-USERNAME.github.io/REPO-NAME/`.

## Optional: count visitors without tracking anyone

The page collects nothing. If you want to know how many people use your copy, add a cookieless counter such as
GoatCounter, Plausible or Cloudflare Web Analytics by pasting its one-line script just before `</body>` in `index.html`.
Counters like these see visits, not CVs, and count visitors approximately. If you add one, update the "Private" line
on the page and `PRIVACY.md` to say that visits are counted. Do not log what people paste.

## Install (command line)

```bash
pip install python-docx
# optional, for the page-count check on .docx: LibreOffice (soffice) and poppler-utils (pdfinfo)
# optional, for .pdf CVs: poppler-utils (pdftotext)
```

## Use

```bash
python3 ats_check.py my_cv.docx job_description.txt --location Gurgaon --company "Acme"
python3 ats_check.py my_cv.pdf job_description.txt --out report.md
```

- CV: `.docx` or `.pdf`. JD: `.txt`, `.md`, `.docx`, `.pdf`, or `-` to paste through stdin.
- `--company` takes comma-separated words (the employer's name) to ignore, so they aren't counted as keywords.
- Try the sample: `python3 ats_check.py my_cv.docx examples/sample_jd.txt`

## How to read the result

| Verdict | Meaning |
|---|---|
| SEND | Strong match and no knock-out risks |
| FIX FIRST | Close. Add missing terms you can honestly claim, then re-run |
| LONG SHOT | Likely ranked low. Apply through a referral or recruiter if you can |
| SKIP or REFER | A hard filter probably fails |

## Limits

- This is a proxy. Real ATS products (Workday, Taleo, Greenhouse, Naukri and others) don't publish their rules
  and differ by employer. A high score is not a promise of a shortlist.
- The built-in synonym list is written for Learning & Development and HR roles. It works on other fields through
  plain keyword matching, but synonyms won't be as smart. Add your own to the `SYN` dictionary in `ats_check.py`.
- Keyword lists can include noise. Use judgement.
- Never add a keyword you can't back up in an interview.

## Contributing

Pull requests are welcome, especially for synonym lists in other fields, better industry detection,
and tests. MIT licensed.

## Privacy

See `PRIVACY.md`. In short: your CV never leaves your browser.
