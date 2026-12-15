#!/usr/bin/env python3
"""
CV vs JD pre-send checker (ATS proxy).

Usage:
  python3 ats_check.py CV.docx JD.txt [--years N] [--location CITY] [--company WORDS] [--out report.md]

CV: .docx or .pdf.  JD: .txt / .md / .docx / .pdf, or "-" to read stdin.

Real ATS products differ and none publish their rules. This tool checks the things
nearly all of them do: keyword match, knock-out filters (experience, education,
location, industry), title match and parseability. Treat the score as a guide.
"""
import argparse, re, subprocess, sys, zipfile, collections



MONTHS = {m: i for i, m in enumerate("jan feb mar apr may jun jul aug sep oct nov dec".split(), 1)}

def cv_years(cv_text, today=None):
    """Total working time in years, from date ranges like 'Feb 2025 - May 2026' or '2010 - 2013'.
    Overlaps are merged; gaps are not counted."""
    import datetime
    today = today or datetime.date.today()
    pat = re.compile(r"(?:(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+)?((?:19|20)\d\d)\s*[\u2013\u2014-]+\s*(?:(?:(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s+)?((?:19|20)\d\d)|(present|current|till date|now))", re.I)
    spans = []
    for m in pat.finditer(cv_text):
        m1, y1, m2, y2, pres = m.groups()
        s = int(y1) * 12 + (MONTHS[m1.lower()[:3]] if m1 else 1)
        if pres: e = today.year * 12 + today.month
        else: e = int(y2) * 12 + (MONTHS[m2.lower()[:3]] if m2 else 12)
        if e >= s and (e - s) <= 12 * 40: spans.append((s, e))
    spans.sort(); merged = []
    for s_, e_ in spans:
        if merged and s_ <= merged[-1][1]: merged[-1][1] = max(merged[-1][1], e_)
        else: merged.append([s_, e_])
    return round(sum(e - s for s, e in merged) / 12, 1)

def cv_education(cv_text):
    t = norm(cv_text)
    ed = set()
    if re.search(r"\bmba\b|\bpgdm\b|\bpgp\b|master of business", t): ed.add("mba")
    if re.search(r"master|\bm\.?sc\b|\bm\.?a\b|\bm\.?tech\b|\bm\.?com\b|\bpgdm\b|\bmba\b|post ?graduate|\bpgd", t): ed.add("pg")
    if re.search(r"\bphd\b|doctorate", t): ed.add("phd")
    if re.search(r"bachelor|\bb\.?sc\b|\bb\.?a\b|\bb\.?tech\b|\bb\.?e\b|\bb\.?com\b|graduate", t): ed.add("ug")
    return ed

def cv_has_cert(cv_text, cert):
    return re.search(r"(?<![a-z0-9])" + re.escape(cert.lower()) + r"(?![a-z0-9])", cv_text.lower()) is not None

INDUSTRY_SYNONYMS = {
    "Manufacturing": ["manufactur", "plant", "factory", "production"], "BFSI": ["bfsi", "bank", "insurance", "lending", "nbfc", "financial services", "credit"],
    "Banking": ["bank"], "Insurance": ["insurance"], "Pharma": ["pharma", "life science"], "Healthcare": ["healthcare", "hospital", "clinical"],
    "Hospital": ["hospital"], "Retail": ["retail", "store"], "FMCG": ["fmcg", "consumer goods"], "Telecom": ["telecom", "telco", "mobile network"],
    "IT services": ["it services", "software services", "technology services", "it consulting"], "Shared services": ["shared service", "gbs", "gcc", "captive"],
    "GCC": ["gcc", "global capability"], "SaaS": ["saas", "software as a service", "hr-tech", "hrtech"], "Consulting": ["consulting", "consultancy", "advisory"],
    "Logistics": ["logistic", "supply chain", "courier", "freight"], "Automotive": ["automotive", "auto-tech", "automobile", "vehicle", "cars"],
    "BPO": ["bpo", "bpm", "contact centre", "contact center", "call centre", "call center", "customer service"], "EdTech": ["edtech", "education", "ed-tech"],
    "E-commerce": ["e-commerce", "ecommerce", "marketplace", "online retail"],
}
def cv_has_industry(cv_text, label):
    t = cv_text.lower()
    return any(k in t for k in INDUSTRY_SYNONYMS.get(label, [label.lower()]))

# ---------- text extraction ----------
def read_text(path):
    if path == "-":
        return sys.stdin.read()
    p = path.lower()
    if p.endswith(".docx"):
        import docx
        d = docx.Document(path)
        parts = [x.text for x in d.paragraphs]
        for t in d.tables:
            for r in t.rows:
                for c in r.cells:
                    parts.append(c.text)
        return "\n".join(parts)
    if p.endswith(".pdf"):
        return subprocess.run(["pdftotext", "-layout", path, "-"], capture_output=True, text=True).stdout
    return open(path, encoding="utf-8", errors="ignore").read()

def norm(s):
    s = s.lower().replace("&", " and ").replace("/", " ").replace("–", "-").replace("—", "-")
    return re.sub(r"[^a-z0-9+#.\- ]", " ", s)

def stem(w):
    for suf in ("ing", "ment", "ions", "ion", "ies", "ed", "es", "s"):
        if w.endswith(suf) and len(w) - len(suf) >= 4:
            return w[: -len(suf)]
    return w

def toks(s):
    return [stem(w.strip(".-")) for w in norm(s).split() if w.strip(".-")]

TOOLS = ["sharepoint", "confluence", "notion", "google drive", "excel", "google sheets", "power bi", "tableau", "sql", "python", "sap", "successfactors",
         "workday", "cornerstone", "degreed", "docebo", "moodle", "coursera", "udemy", "linkedin learning", "articulate", "storyline", "captivate",
         "camtasia", "canva", "jira", "slack", "teams", "zoom", "salesforce", "servicenow", "zendesk", "oracle", "kronos", "darwinbox", "naukri"]

STOP = set("""a an the and or of to in for on with by at as is are be will can this that these those from into our your you we
their they it its such other more also any all per etc including include includes within across over under via using use used
role roles job position candidate candidates ability strong good excellent experience experienced years year work working
team teams company organisation organization responsible responsibilities responsibility key required requirements preferred
should must have has had who which what when where how new join looking seeking apply opportunity description summary about
help ensure ensuring maintain maintaining coordinate coordinating schedule scheduling organize organise organizing partner partnering
internal external employee employees resource resources base information sessions session maintain conduct establish track tracking
generate generating assign assigning upload uploading troubleshoot update updated ensure ensures capture collaborate collaboration
central periodic clear concise smooth smoothly proactive attitude structured mindset improve improving improvement quickly
monthly daily weekly annual annually name model ensuring teams agenda entity entities
drive driving lead leading manage managing support supporting provide providing develop developing
build building across business related relevant knowledge skills skill understanding level levels head senior""".split())

# Synonyms / phrase families so "L&D" matches "Learning and Development" etc.
SYN = {
    "learning and development": ["l and d", "ld", "learning development", "training and development", "talent development", "capability building", "capability development"],
    "organisation development": ["organization development", "organisational development", "organizational development", "od", "org development"],
    "leadership development": ["leadership programs", "leadership programmes", "leadership readiness", "manager development", "leadership capability"],
    "training needs analysis": ["tna", "training needs", "skill gap", "skills gap", "capability mapping", "talent capability mapping"],
    "succession planning": ["succession", "talent mapping"],
    "learning management system": ["lms", "learning platform", "learning platforms", "digital learning platforms"],
    "train the trainer": ["ttt", "trainer team", "facilitator"],
    "e-learning": ["elearning", "digital learning", "e learning", "online learning", "articulate", "storyline"],
    "return on investment": ["roi", "impact analytics", "learning impact", "program effectiveness", "kirkpatrick"],
    "change management": ["change enablement", "change"],
    "stakeholder management": ["stakeholder collaboration", "stakeholder engagement", "stakeholders"],
    "ai": ["artificial intelligence", "ai enabled", "ai driven", "genai", "generative ai", "ai tools"],
    "onboarding": ["induction", "new hire training", "new-hire"],
    "sales training": ["sales enablement", "sales capability", "sales l and d"],
    "behavioural training": ["behavioral training", "soft skills", "behavioural and soft skills"],
    "competency framework": ["competency model", "competency mapping", "competencies"],
    "talent management": ["talent development", "talent mapping", "talent"],
    "vendor management": ["vendor and budget management", "vendors", "partner network"],
    "budget": ["budgeting", "budget management", "budget ownership"],
}
SYN_LOOKUP = collections.defaultdict(set)
for k, vs in SYN.items():
    group = {k, *vs}
    for g in group:
        SYN_LOOKUP[g] |= group

def has_phrase(cv_norm, cv_stems, phrase):
    phrase = norm(phrase).strip()
    cands = SYN_LOOKUP.get(phrase, {phrase})
    for c in cands:
        c = norm(c).strip()
        if re.search(r"(?<![a-z0-9])" + re.escape(c) + r"(?![a-z0-9])", cv_norm):
            return True
        cs = " ".join(stem(w) for w in c.split())
        if cs and cs in cv_stems:
            return True
    return False

# ---------- JD term extraction ----------
def clean_jd(jd, company_words=()):
    lines, skip, out = jd.splitlines(), False, []
    for ln in lines:
        l = ln.strip().lower()
        if re.match(r"^(about|welcome to|who we are|why join|our (story|mission|culture))", l):
            skip = True; continue
        if re.match(r"^(job (purpose|description|summary)|responsibilit|requirement|qualification|key skills|skills|what you|role|competenc|relevant work|education)", l):
            skip = False
        if not skip:
            out.append(ln)
    txt = "\n".join(out) if out else jd
    for w in company_words:
        txt = re.sub(re.escape(w), " ", txt, flags=re.I)
    return txt

GENERIC = set("excellence agenda world group service services entity entities limited level acumen commercial expert stakeholder mindset focus ownership bias".split())

def jd_terms(jd):
    t = [w for w in toks(jd)]
    freq = collections.Counter()
    n = len(t)
    for i in range(n):
        for L in (1, 2, 3):
            if i + L > n:
                continue
            g = t[i:i + L]
            if any(w in STOP or len(w) < 2 for w in (g[0], g[-1])) or any(w.isdigit() for w in g):
                continue
            if L == 1 and (g[0] in STOP or len(g[0]) < 3):
                continue
            freq[" ".join(g)] += 1
    # keep phrases from the synonym dictionary regardless of frequency
    jd_n = norm(jd)
    forced = set()
    for k in SYN:
        grp = SYN_LOOKUP[k]
        for g in grp:
            if re.search(r"(?<![a-z0-9])" + re.escape(norm(g).strip()) + r"(?![a-z0-9])", jd_n):
                forced.add(k)
                break
    # rank: multi-word phrases repeated, or single words repeated 2+
    scored = {}
    for g, c in freq.items():
        words = g.split()
        if len(words) == 1 and c < 3:
            continue
        if len(words) > 1 and c < 2:
            continue
        if len(words) == 1 and g in GENERIC: continue
        if any(w in GENERIC for w in words) and len(words) == 1: continue
        scored[g] = c * (1 + 0.5 * (len(words) - 1))
    # drop sub-phrases dominated by a longer phrase with same count
    keep = {}
    for g, s in sorted(scored.items(), key=lambda x: -x[1]):
        if any(g != o and g in o and freq[o] >= freq[g] for o in scored):
            continue
        keep[g] = s
    for tl in TOOLS:
        if re.search(r"(?<![a-z0-9])" + re.escape(tl) + r"(?![a-z0-9])", jd_n):
            forced.add(tl)
    forced_vars = set()
    for k in forced:
        forced_vars |= {" ".join(stem(w) for w in norm(x).split()) for x in SYN_LOOKUP[k]}
    top = [g for g, _ in sorted(keep.items(), key=lambda x: -x[1]) if g not in forced_vars][:30]
    return top, sorted(forced)

# ---------- knock-out detection ----------
def jd_years(jd):
    s = norm(jd)
    m = re.findall(r"(\d{1,2})\s*(?:-|to)\s*(\d{1,2})\s*\+?\s*(?:years|yrs)", s)
    rng = [(int(a), int(b)) for a, b in m if int(b) >= int(a)]
    m2 = re.findall(r"(\d{1,2})\s*\+\s*(?:years|yrs)", s) + re.findall(r"(?:minimum|at least|min\.?)\s*(?:of\s*)?(\d{1,2})\s*(?:years|yrs)", s)
    plus = [int(x) for x in m2]
    return rng, plus

def edu_requirements(jd):
    s = norm(jd)
    out = []
    if re.search(r"\bmba\b|\bpgdm\b|\bpgp\b|master of business", s):
        soft = re.search(r"(mba|pgdm|pgp)\b[^.]{0,40}(preferred|a plus|desirable|good to have|nice to have|advantage)|(preferred|desirable|advantage)[^.]{0,25}\b(mba|pgdm|pgp)\b", s)
        out.append("MBA (preferred)" if soft else "MBA / PGDM")
    if re.search(r"post\s*graduate|postgraduate|master'?s|\bpg\b", s): out.append("Post graduate")
    if re.search(r"\bhr\b|human resource", s) and out: out.append("HR specialisation")
    if re.search(r"\bphd\b|doctorate", s): out.append("PhD")
    if re.search(r"\bcertif", s):
        certs = re.findall(r"\b(shrm|cipd|hrci|phr|sphr|cpld|ptd|catd|six sigma|pmp|prince2|cmmi|kirkpatrick|ccp|ata|cpta)\b", s)
        out += [f"Certification: {c.upper()}" for c in sorted(set(certs))]
    return out

INDUSTRY_WORDS = {
    "manufacturing": "Manufacturing", "bfsi": "BFSI", "banking": "Banking", "insurance": "Insurance", "pharma": "Pharma",
    "healthcare": "Healthcare", "hospital": "Hospital", "retail": "Retail", "fmcg": "FMCG", "telecom": "Telecom",
    "it services": "IT services", "shared service": "Shared services", "gcc": "GCC", "saas": "SaaS", "consulting": "Consulting",
    "logistics": "Logistics", "automotive": "Automotive", "bpo": "BPO", "edtech": "EdTech", "e-commerce": "E-commerce", "ecommerce": "E-commerce",
}
def jd_title(jd):
    ls = [x.strip() for x in jd.splitlines() if x.strip()]
    for i, x in enumerate(ls[:-1]):
        if re.match(r"^(job title|title|role|position)\s*:?$", x, re.I):
            return ls[i + 1]
    for line in jd.splitlines():
        l = line.strip()
        if l and len(l) < 120 and not l.lower().startswith(("http", "about", "we ")):
            return re.sub(r"^(job title|title|role|position)\s*[:\-]?\s*", "", l, flags=re.I)
    return ""

SCOPE_FLAGS = [  # JD asks for things the CV may not prove: (regex, label)
    (r"p\s*&\s*l|profit and loss|revenue target|commercial accountab|business development", "P&L / commercial accountability"),
    (r"\bcmmi\b|six sigma|lean\b|iso\s*9001", "Process-excellence frameworks (CMMI / Six Sigma / ISO)"),
    (r"\bmba\b", "MBA mentioned"),
    (r"corporate communication", "Corporate communications scope"),
    (r"\bcoe\b|centre of excellence|center of excellence", "CoE ownership"),
    (r"\bboard\b|chairman|c-suite|\bcxo\b|\bceo\b", "Board / CXO-level exposure"),
    (r"\bglobal\b|multi-country|apac|emea|\bus\b team", "Global / multi-region scope"),
    (r"\bcoding\b|\bpython\b|machine learning|build ai|llm|prompt engineering|data scien", "Hands-on AI / technical building"),
    (r"direct reports?|team of \d+|\d+\s*\+?\s*(?:direct )?reports", "Team-size requirement"),
    (r"\bsap\b|successfactors|workday|cornerstone|degreed|docebo", "Named platform experience"),
]

# ---------- CV format checks ----------
def format_checks(cv_path, cv_text):
    issues, ok = [], []
    if cv_path.lower().endswith(".docx"):
        import docx
        d = docx.Document(cv_path)
        if d.tables: issues.append(f"{len(d.tables)} table(s) found: many ATS parsers scramble tables.")
        else: ok.append("No tables")
        z = zipfile.ZipFile(cv_path)
        names = " ".join(z.namelist())
        if "media/" in names: issues.append("Embedded images found: ATS ignores image text.")
        else: ok.append("No images")
        hdr = any(p.text.strip() for s in d.sections for p in s.header.paragraphs)
        if hdr: issues.append("Text in page header: some ATS skip headers, so keep contact details in the body.")
        else: ok.append("Header area empty")
        fonts = {r.font.name for p in d.paragraphs for r in p.runs if r.font.name}
        if fonts and not fonts <= {"Calibri", "Arial", "Times New Roman", "Cambria", "Georgia", "Garamond", "Verdana", "Tahoma"}:
            issues.append(f"Unusual fonts: {', '.join(sorted(fonts))}")
        elif fonts: ok.append("Standard font(s): " + ", ".join(sorted(fonts)))
    low = cv_text.lower()
    for sec, pat in [("Professional Summary", r"professional summary|summary|profile"), ("Core Competencies / Skills", r"core competenc|skills"),
                     ("Professional Experience", r"professional experience|work experience|experience"), ("Education", r"education")]:
        (ok if re.search(pat, low) else issues).append(f"Section {'present' if re.search(pat, low) else 'MISSING'}: {sec}")
    if not re.search(r"[\w.+-]+@[\w-]+\.[\w.]+", cv_text): issues.append("Email not found")
    else: ok.append("Email found")
    if not re.search(r"\+?\d[\d\s-]{8,}", cv_text): issues.append("Phone not found")
    else: ok.append("Phone found")
    if not re.search(r"(19|20)\d\d\s*[–-]\s*((19|20)\d\d|present)", cv_text, re.I): issues.append("Date ranges not parseable (use 'Mon YYYY – Mon YYYY')")
    else: ok.append("Date ranges parseable")
    if cv_path.lower().endswith(".docx"):
        try:
            r = subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", "/tmp/atscheck", cv_path],
                               capture_output=True, text=True, timeout=120)
            pdf = "/tmp/atscheck/" + re.sub(r"\.docx$", ".pdf", cv_path.split("/")[-1])
            info = subprocess.run(["pdfinfo", pdf], capture_output=True, text=True).stdout
            pg = int(re.search(r"Pages:\s+(\d+)", info).group(1))
            (ok if pg <= 2 else issues).append(f"Length: {pg} page(s)" + ("" if pg <= 2 else " (target is 2)"))
        except Exception:
            pass
    return ok, issues

# ---------- main ----------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("cv"); ap.add_argument("jd")
    ap.add_argument("--years", type=float, default=None, help="override total experience; default is computed from the CV dates")
    ap.add_argument("--location", default="", help="role location, e.g. Gurgaon")
    ap.add_argument("--company", default="", help="comma-separated company words to ignore, e.g. welspun,wtsl")
    ap.add_argument("--out", default="")
    a = ap.parse_args()

    cv = read_text(a.cv); jd_raw = read_text(a.jd)
    jd = clean_jd(jd_raw, a.company.split(',') if a.company else ())
    cv_n = norm(cv); cv_stems = " ".join(toks(cv))
    terms, forced = jd_terms(jd)
    if a.years is None: a.years = cv_years(cv)
    cv_ed = cv_education(cv)

    # 1. keyword match
    surf = {}
    for w in norm(jd).split():
        surf.setdefault(stem(w.strip(".-")), w.strip(".-"))
    terms = [" ".join(surf.get(x, x) for x in t.split()) if t not in forced else t for t in terms]
    allterms = list(dict.fromkeys(forced + terms))
    hit, miss = [], []
    for t in allterms:
        (hit if has_phrase(cv_n, cv_stems, t) else miss).append(t)
    kw_pct = 100 * len(hit) / max(1, len(allterms))

    # 2. title match
    title = jd_title(jd_raw)
    tt = [w for w in toks(title) if w not in STOP or w in ("head",)]
    title_words = [w for w in tt if w not in ("head", "senior", "manager", "director", "avp", "and", "of")]
    first_screen = " ".join(cv.splitlines()[:12]).lower()
    title_hits = [w for w in title_words if w in " ".join(toks(first_screen))]
    title_pct = 100 * len(title_hits) / max(1, len(title_words))

    # 3. knock-outs
    ko, warn = [], []
    rng, plus = jd_years(jd)
    for lo, hi in rng:
        if a.years > hi + 4: warn.append(f"Experience: JD asks {lo}-{hi} yrs; your CV shows about {a.years:g}. You may be seen as over-qualified.")
        elif a.years < lo: ko.append(f"Experience: JD asks {lo}-{hi} yrs; your CV shows about {a.years:g}.")
    for p in plus:
        if a.years < p: ko.append(f"Experience: JD asks {p}+ yrs; your CV shows about {a.years:g}.")
    for e in edu_requirements(jd):
        if e == "MBA (preferred)":
            if "mba" not in cv_ed: warn.append("Education: JD prefers an MBA/PGDM and your CV doesn't show one. It helps but is not a hard requirement.")
        elif e.startswith("MBA"):
            if "mba" not in cv_ed: ko.append("Education: JD asks for an MBA/PGDM and your CV doesn't show one. A strict ATS filter may reject it.")
        elif e == "Post graduate":
            if "pg" not in cv_ed: ko.append("Education: JD asks for a post graduate degree and your CV doesn't show one.")
        elif e == "PhD":
            if "phd" not in cv_ed: ko.append("Education: JD asks for a PhD and your CV doesn't show one.")
        elif e.startswith("Certification"):
            c = e.split(": ")[1]
            if not cv_has_cert(cv, c): warn.append(f"{e} is requested and isn't on your CV. Add it only if you hold it.")
    jl = norm(jd)
    for kw, lab in INDUSTRY_WORDS.items():
        if re.search(r"(?<![a-z])" + re.escape(kw) + r"(?![a-z])", jl) and not cv_has_industry(cv, lab):
            warn.append(f"Industry: JD mentions {lab}; your CV doesn't evidence it.")
    flags = []
    for pat, lab in SCOPE_FLAGS:
        if re.search(pat, jl):
            flags.append(lab)
    loc_note = ""
    if a.location:
        loc_note = "Location in CV: OK" if a.location.lower() in cv_n else f"'{a.location}' not mentioned in CV; add 'open to relocation to {a.location}' to the Location bullet."

    ok, issues = format_checks(a.cv, cv)

    # 4. score
    score = 0.55 * kw_pct + 0.15 * title_pct + 0.15 * (100 if not ko else 40 if len(ko) == 1 else 0) + 0.15 * (100 - min(100, 20 * len(issues)))
    score -= min(15, 4 * len(set(w.split(":")[0] for w in warn)))
    score = max(0, min(100, round(score)))
    verdict = ("SEND", "Strong match") if score >= 75 and not ko else \
              ("FIX FIRST", "Close; add the missing terms you can honestly claim") if score >= 60 and not ko else \
              ("LONG SHOT", "Likely filtered or ranked low; apply only via referral or recruiter") if not ko else \
              ("SKIP or REFER", "Hard filter likely fails; a referral is the only route")

    L = []
    L.append(f"# ATS pre-send check\n\n**CV:** {a.cv.split('/')[-1]}\n**Role:** {title or 'n/a'}\n")
    L.append(f"## Verdict: {verdict[0]}  ({score}/100)\n{verdict[1]}\n")
    L.append("| Check | Result |\n|---|---|")
    L.append(f"| Keyword match | {len(hit)}/{len(allterms)} ({kw_pct:.0f}%) |")
    L.append(f"| Title/headline words | {title_pct:.0f}% ({', '.join(title_hits) or 'none'}) |")
    L.append(f"| Knock-out risks | {len(ko)} |")
    L.append(f"| Format issues | {len(issues)} |")
    if ko:
        L.append("\n## Likely knock-outs\n" + "\n".join(f"- {x}" for x in ko))
    if warn:
        L.append("\n## Warnings\n" + "\n".join(f"- {x}" for x in dict.fromkeys(warn)))
    if flags:
        L.append("\n## JD asks for these; check your CV genuinely evidences each one\n" + "\n".join(f"- {x}" for x in flags))
    if loc_note:
        L.append(f"\n## Location\n- {loc_note}")
    L.append("\n## Missing keywords (add only if TRUE for you)\n" + ("\n".join(f"- {m}" for m in miss[:25]) or "- none"))
    L.append("\n## Matched keywords\n" + (", ".join(hit[:40]) or "none"))
    L.append("\n## Format / parseability\n" + "\n".join(f"- OK: {x}" for x in ok) + ("\n" if ok and issues else "") + "\n".join(f"- FIX: {x}" for x in issues))
    L.append("\n---\n*Proxy tool. Real ATS rules differ by employer. Never add a keyword you can't back up in an interview.*")
    rep = "\n".join(L)
    print(rep)
    if a.out:
        open(a.out, "w").write(rep)

if __name__ == "__main__":
    main()
