#!/usr/bin/env python3
"""
Veterinary staff roster crawler (replacement for the Google CSE), with prompt-based filtering.

Output (roster.xlsx + roster.csv):
  Name | Position | Location | Hospital Name | Email Address | Phone Number | Source URL | Contact Type

Setup:   pip install httpx beautifulsoup4 lxml openpyxl
Examples:
  python vet_scraper.py --limit 20
  python vet_scraper.py --prompt "veterinarians at NVA hospitals in Texas"        # needs ANTHROPIC_API_KEY
  python vet_scraper.py --prompt "practice managers and technicians in Phoenix or Tucson, AZ"
  python vet_scraper.py --state OH,MI --group VetCor --position veterinarian      # no API key needed
  python vet_scraper.py --hospital "all pets" --position veterinarian,technician
  python vet_scraper.py --prompt "surgeons or specialists in Florida" --llm       # --llm = AI page reading fallback
Resumable: re-run the same command; finished sites are skipped (crawl_state.jsonl).
Changing filters re-uses saved pages' results when possible; roster files always reflect the CURRENT filters.
"""
import argparse, asyncio, csv, json, os, re, sys, time
from urllib.parse import urljoin, urlparse
from urllib import robotparser
import httpx
from bs4 import BeautifulSoup

UA = "Mozilla/5.0 (compatible; VetRosterBot/1.0; research use)"
STATE = "crawl_state.jsonl"
SKIP_DOMAINS = {"linkedin.com", "www.linkedin.com"}
TEAM_WORDS = re.compile(r"(team|staff|doctor|veterinarian|vets?\b|dvm|meet|our-people|providers|about)", re.I)
COMMON_PATHS = ["/team", "/our-team", "/meet-the-team", "/staff", "/our-staff",
                "/veterinarians", "/doctors", "/our-doctors", "/about-us", "/about"]
SKIP_LINK = re.compile(r"\.(pdf|jpg|jpeg|png|gif|zip)$|mailto:|tel:|/blog|/news|/cart|/shop", re.I)

STATES = {"AL":"Alabama","AK":"Alaska","AZ":"Arizona","AR":"Arkansas","CA":"California","CO":"Colorado",
 "CT":"Connecticut","DE":"Delaware","DC":"District of Columbia","FL":"Florida","GA":"Georgia","HI":"Hawaii",
 "ID":"Idaho","IL":"Illinois","IN":"Indiana","IA":"Iowa","KS":"Kansas","KY":"Kentucky","LA":"Louisiana",
 "ME":"Maine","MD":"Maryland","MA":"Massachusetts","MI":"Michigan","MN":"Minnesota","MS":"Mississippi",
 "MO":"Missouri","MT":"Montana","NE":"Nebraska","NV":"Nevada","NH":"New Hampshire","NJ":"New Jersey",
 "NM":"New Mexico","NY":"New York","NC":"North Carolina","ND":"North Dakota","OH":"Ohio","OK":"Oklahoma",
 "OR":"Oregon","PA":"Pennsylvania","RI":"Rhode Island","SC":"South Carolina","SD":"South Dakota",
 "TN":"Tennessee","TX":"Texas","UT":"Utah","VT":"Vermont","VA":"Virginia","WA":"Washington",
 "WV":"West Virginia","WI":"Wisconsin","WY":"Wyoming"}
NAME_TO_ST = {v.lower(): k for k, v in STATES.items()}
ST_ALT = "|".join(STATES)

# ---------------------------------------------------------------- position taxonomy
CATS = ["technician", "assistant", "receptionist", "manager", "veterinarian", "other"]  # classification order matters
CAT_RX = {
    "technician": r"technician|\bCVT\b|\bLVT\b|\bRVT\b|\bLVMT\b|vet tech|veterinary nurse|\bnurse\b",
    "assistant": r"assistant",
    "receptionist": r"reception|client care|front desk|client service|care coordinator|client relations",
    "manager": r"manager|administrator|director of operations|hospital director|practice director",
    "veterinarian": r"veterinarian|\bDVM\b|\bVMD\b|\bdoctor\b|\bDr\b|medical director|chief of staff|surgeon|internist|"
                    r"cardiolog|oncolog|dermatolog|radiolog|ophthalmolog|neurolog|specialist|clinician|\bowner\b",
    "other": r"groom|kennel|boarding|trainer|bather",
}
CAT_SYN = {  # words a user might say -> category
    "veterinarian": "veterinarian", "veterinarians": "veterinarian", "vet": "veterinarian", "vets": "veterinarian",
    "doctor": "veterinarian", "doctors": "veterinarian", "dvm": "veterinarian", "surgeon": "veterinarian",
    "specialist": "veterinarian", "specialists": "veterinarian",
    "technician": "technician", "technicians": "technician", "tech": "technician", "techs": "technician",
    "nurse": "technician", "nurses": "technician", "cvt": "technician", "lvt": "technician", "rvt": "technician",
    "assistant": "assistant", "assistants": "assistant",
    "receptionist": "receptionist", "receptionists": "receptionist", "front desk": "receptionist",
    "client care": "receptionist", "manager": "manager", "managers": "manager", "practice manager": "manager",
    "practice managers": "manager", "hospital manager": "manager", "administrator": "manager",
    "other": "other", "groomer": "other", "kennel": "other",
}
def classify(text):
    for c in CATS:
        if re.search(CAT_RX[c], text, re.I): return c
    return ""
def norm_cat(word):
    w = word.strip().lower()
    return CAT_SYN.get(w) or CAT_SYN.get(w.rstrip("s")) or (w if w in CATS else None)

CRED = (r"(?:D\.?V\.?M\.?|V\.?M\.?D\.?|BVSc|BVetMed|B\.?V\.?Sc|MRCVS|DACVIM|DACVS|DACVECC|DACVD|DACVO|DACVR|DACVN|"
        r"DACVB|DACVAA|DABVP|DACZM|CVA|CCRP|CVPP|MS|PhD|MBA|MPH|MVSc|CVT|LVT|RVT|LVMT|VTS|CPDT)")
CRED_LIST = rf"{CRED}(?:\s*[,&/]\s*{CRED})*"
NAME = r"[A-Z][A-Za-z'’\-]+\.?(?:\s+[A-Z]\.?)?(?:\s+(?:de|De|van|Van|von|Von|la|La)?\s?[A-Z][A-Za-z'’\-]+){1,2}"
P_CRED = re.compile(rf"({NAME}),?\s+({CRED_LIST})\b")
P_DR = re.compile(rf"\bDr\.?\s+({NAME}|[A-Z][a-z'’\-]+)(?:,?\s+({CRED_LIST})\b)?")
P_NAMEONLY = re.compile(rf"^\s*({NAME})(?:,?\s+({CRED_LIST}))?\s*$")
NOT_NAME = re.compile(r"\b(Hospital|Clinic|Animal|Veterinary|Center|Team|Staff|Our|Meet|Pet|Pets|Care|Services|Service|"
                      r"Associate|Medical|Doctor|Doctors|Practice|Owner|Manager|Technician|Technicians|Assistant|"
                      r"Assistants|Receptionist|Contact|About|Home|Hours|Request|Appointment|Learn|More|Read|View|"
                      r"Schedule|Welcome|Join|Careers|Location|Locations|Specialty|Emergency|Urgent|Dental|Boarding|"
                      r"Grooming|Wellness|Surgery|Diagnostics|Pharmacy|Resources|Client|Clients|Front|Desk|Office|"
                      r"Open|Closed|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday)\b")
ROLES = (r"(?:Veterinarian|Veterinary Technician|Veterinary Assistant|Veterinary Nurse|Vet Tech|Technician|Assistant|"
         r"Manager|Receptionist|Administrator|Director|Owner|Co-Owner|Founder|Partner|Specialist|Surgeon|Cardiologist|"
         r"Internist|Radiologist|Oncologist|Dermatologist|Neurologist|Ophthalmologist|Coordinator|Groomer|Nurse|"
         r"Clinician|Specialist)")
ROLE_PHRASE = re.compile(rf"((?:[A-Z][A-Za-z&\-]+\s+){{0,3}}{ROLES}(?:\s+(?:and|&|/)\s+{ROLES})?)")

PHONE_RX = re.compile(r"(?<!\d)\(?([2-9]\d{2})\)?[\s.\-–]*([2-9]\d{2})[\s.\-–]*(\d{4})(?!\d)")
EMAIL_RX = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")
JUNK_EMAIL = re.compile(r"(wixpress|sentry|example\.|domain\.com|yourdomain|@2x|\.png|\.jpg|\.gif|\.webp|\.svg|noreply|no-reply)", re.I)
ADDR_RX = re.compile(rf"([A-Z][A-Za-z.'’\- ]{{2,28}}?),?\s+({ST_ALT})\.?\s+(\d{{5}})(?:-\d{{4}})?\b")

def clean(s): return re.sub(r"\s+", " ", s or "").strip()
def fmt_phone(m): return f"({m.group(1)}) {m.group(2)}-{m.group(3)}"
def decode_cf(hexstr):
    try:
        k = int(hexstr[:2], 16)
        return "".join(chr(int(hexstr[i:i + 2], 16) ^ k) for i in range(2, len(hexstr), 2))
    except Exception: return ""

def find_emails(node):
    out = []
    for a in node.find_all("a", href=True):
        h = a["href"]
        if h.lower().startswith("mailto:"):
            out.append(h[7:].split("?")[0].strip())
    for el in node.find_all(attrs={"data-cfemail": True}):
        out.append(decode_cf(el["data-cfemail"]))
    for el in node.find_all("a", href=re.compile(r"/cdn-cgi/l/email-protection#")):
        out.append(decode_cf(el["href"].split("#")[-1]))
    out += EMAIL_RX.findall(node.get_text(" "))
    return [e for e in dict.fromkeys(x.strip().lower() for x in out if x) if not JUNK_EMAIL.search(e) and "@" in e]

def find_phones(node):
    out = []
    for a in node.find_all("a", href=True):
        if a["href"].lower().startswith("tel:"):
            digits = re.sub(r"\D", "", a["href"].split(":", 1)[1])[-10:]
            if len(digits) == 10 and digits[0] in "23456789": out.append(f"({digits[:3]}) {digits[3:6]}-{digits[6:]}")
            else:
                m = PHONE_RX.search(a.get_text(" "))
                if m: out.append(fmt_phone(m))
    out += [fmt_phone(m) for m in PHONE_RX.finditer(node.get_text(" "))]
    return list(dict.fromkeys(out))

# ---------------------------------------------------------------- site-level info
def site_name(soup, domain):
    og = soup.find("meta", property="og:site_name")
    if og and og.get("content"): return clean(og["content"])
    if soup.title and soup.title.string:
        t = soup.title.string
        parts = [clean(p) for p in re.split(r"\s[|\-–—:]\s|\|", t) if clean(p)]
        hosp = [p for p in parts if re.search(r"(animal|vet|pet|hospital|clinic|paw)", p, re.I)]
        return (max(hosp, key=len) if hosp else (parts or [domain])[-1])[:80]
    return domain

def find_location(soup):
    """Return dict(city,state,zip,text) from JSON-LD or the first 'City, ST 12345' in the page."""
    for tag in soup.find_all("script", type="application/ld+json"):
        try: data = json.loads(tag.string or "")
        except Exception: continue
        stack = data if isinstance(data, list) else [data]
        while stack:
            d = stack.pop()
            if isinstance(d, dict):
                if "@graph" in d: stack.extend(d["@graph"])
                adr = d.get("address")
                if isinstance(adr, dict) and adr.get("addressLocality") and adr.get("addressRegion"):
                    st = adr["addressRegion"].strip()
                    st = st.upper() if st.upper() in STATES else NAME_TO_ST.get(st.lower(), st.upper()[:2])
                    return dict(city=clean(adr["addressLocality"]), state=st, zip=str(adr.get("postalCode", ""))[:5])
    foot = soup.find("footer")
    for scope in ([foot] if foot else []) + [soup]:
        m = ADDR_RX.search(clean(scope.get_text(" ")))
        if m:
            city = re.sub(r"^.*\b(?:St|Street|Ave|Avenue|Rd|Road|Blvd|Dr|Drive|Ln|Lane|Hwy|Pkwy|Way|Ct|Suite|Ste)\.?\s+", "", m.group(1)).strip(" ,")
            return dict(city=city, state=m.group(2), zip=m.group(3))
    return {}

def loc_str(loc): return f"{loc['city']}, {loc['state']}" if loc.get("city") else ""

def site_contact(soup):
    sc = soup
    foot = soup.find("footer"); head = soup.find("header")
    phones, emails = [], []
    for scope in [head, foot, soup]:
        if scope is None: continue
        if not phones: phones = find_phones(scope)
        if not emails: emails = find_emails(scope)
    return (phones[0] if phones else ""), (emails[0] if emails else "")

# ---------------------------------------------------------------- person extraction
def extract_people(html, want):
    soup = BeautifulSoup(html, "lxml")
    people = {}
    # JSON-LD Person
    for tag in soup.find_all("script", type="application/ld+json"):
        try: data = json.loads(tag.string or "")
        except Exception: continue
        stack = data if isinstance(data, list) else [data]
        while stack:
            d = stack.pop()
            if isinstance(d, dict):
                if "@graph" in d: stack.extend(d["@graph"])
                if d.get("@type") in ("Person", ["Person"]) and d.get("name"):
                    nm, jt = clean(d["name"]), clean(d.get("jobTitle", ""))
                    cat = classify(jt) or ("veterinarian" if re.search(CRED, nm) or re.search(r"\bDr\b", nm) else "")
                    if cat in want:
                        people[nm.lower()] = dict(name=re.sub(r"^Dr\.?\s+", "", nm), position=jt or cat.title(), category=cat,
                                                  email=clean(d.get("email", "")).replace("mailto:", ""),
                                                  phone=(lambda m: fmt_phone(m) if m else "")(PHONE_RX.search(str(d.get("telephone", "")))),
                                                  source="jsonld")
    for t in soup(["script", "style", "noscript"]): t.decompose()
    want_nonvet = bool(set(want) - {"veterinarian"})
    hits, counter = [], {}
    for el in soup.find_all(["h1","h2","h3","h4","h5","h6","p","li","strong","b","span","div","a","figcaption","td"]):
        if el.name in ("div", "li", "td") and el.find(["h1","h2","h3","h4","h5","h6","div","li","p","table"]): continue
        txt = clean(el.get_text(" "))
        if not (4 <= len(txt) <= 140): continue
        found = [(m.group(1), m.group(2) or "", "vet") for m in P_CRED.finditer(txt)]
        found += [(m.group(1), m.group(2) or "", "vet") for m in P_DR.finditer(txt)]
        if want_nonvet:
            m = P_NAMEONLY.match(txt)
            if m: found.append((m.group(1), m.group(2) or "", "name"))
        for nm, cr, kind in found:
            nm = clean(re.sub(r"^Dr\.?\s+", "", nm))
            if NOT_NAME.search(nm) or len(nm) > 45: continue
            if len(nm.split()) == 1 and not cr: continue
            key = nm.lower()
            hits.append((el, nm, cr, kind, key))
            for i, anc in enumerate(el.parents):
                if i > 6: break
                counter.setdefault(id(anc), set()).add(key)
    for el, nm, cr, kind, key in hits:
        card = el
        for i, anc in enumerate(el.parents):
            if i > 5 or len(counter.get(id(anc), ())) != 1: break
            if len(clean(anc.get_text(" "))) > 700: break
            card = anc
        ctext = clean(card.get_text(" "))
        scan = ctext.replace(nm, " ")
        if cr: scan = scan.replace(cr, " ")
        scan = clean(scan)[:500]
        rp = ROLE_PHRASE.search(scan)
        role = clean(rp.group(1)) if rp else ""
        is_vet_cred = bool(re.search(r"(DVM|D\.V\.M|VMD|V\.M\.D|BVSc|MRCVS)", cr, re.I))
        if is_vet_cred: cat = "veterinarian"
        elif kind == "vet": cat = classify(role) or "veterinarian"
        else: cat = classify(role or scan)
        if not cat or cat not in want: continue
        if kind == "name" and not role and cat not in ("technician", "manager", "receptionist", "assistant", "other"): continue
        if kind == "name" and not classify(scan): continue
        em, ph = find_emails(card) if card is not el else [], find_phones(card) if card is not el else []
        rec = dict(name=nm, position=role or cat.title(), category=cat, email=em[0] if em else "", phone=ph[0] if ph else "",
                   source="text")
        old = people.get(key)
        if not old or (rec["email"] and not old["email"]) or (role and old["position"] == old["category"].title()):
            people[key] = {**(old or {}), **{k: v for k, v in rec.items() if v}}
    return list(people.values())

def find_team_links(soup, base):
    host = urlparse(base).netloc.removeprefix("www.")
    out = []
    for a in soup.find_all("a", href=True):
        href = urljoin(base, a["href"]).split("#")[0]
        p = urlparse(href)
        if p.netloc.removeprefix("www.") != host or SKIP_LINK.search(href): continue
        label = clean(a.get_text(" "))
        if TEAM_WORDS.search(p.path) or TEAM_WORDS.search(label):
            score = 2 if re.search(r"(team|staff|doctor|veterinarian|dvm|meet)", p.path + " " + label, re.I) else 1
            out.append((score, href))
    seen, res = set(), []
    for s, h in sorted(out, key=lambda x: -x[0]):
        if h not in seen: seen.add(h); res.append(h)
    return res

# ---------------------------------------------------------------- filters
def norm_state(s):
    s = s.strip()
    return s.upper() if s.upper() in STATES else NAME_TO_ST.get(s.lower())

def compile_filters(f):
    return dict(
        states=sorted({x for x in (norm_state(s) for s in f.get("states", [])) if x}),
        cities=[c.strip().lower() for c in f.get("cities", []) if c.strip()],
        hospitals=[h.strip().lower() for h in f.get("hospitals", []) if h.strip()],
        groups=[g.strip().lower() for g in f.get("groups", []) if g.strip()],
        positions=sorted({c for c in (norm_cat(p) for p in f.get("positions", [])) if c}) or ["veterinarian"],
        titles=[t.strip().lower() for t in f.get("titles", []) if t.strip()],
    )

def alnum(s): return re.sub(r"[^a-z0-9]", "", s.lower())

def hospital_ok(F, clinic, domain):
    if not F["hospitals"]: return True
    blob = alnum(clinic) + "|" + alnum(domain)
    return any(alnum(h) in blob for h in F["hospitals"])

def location_ok(F, loc):
    """True/False, or None when a location filter exists but the site's location is unknown."""
    if not F["states"] and not F["cities"]: return True
    if not loc.get("state"): return None
    if F["states"] and loc["state"] not in F["states"]: return False
    if F["cities"] and not any(c in loc.get("city", "").lower() for c in F["cities"]): return False
    return True

def person_ok(F, p):
    if p["category"] not in F["positions"]: return False
    if F["titles"] and not any(t in p["position"].lower() for t in F["titles"]): return False
    return True

PARSE_SYS = """You convert a recruiter's request about finding people on veterinary hospital websites into JSON filters.
Return ONLY a JSON object with these keys (use [] when the request doesn't constrain that key):
 "states": US state names or 2-letter codes,
 "cities": city names,
 "hospitals": hospital/clinic name fragments (e.g. "All Pets", "Banfield"),
 "groups": parent companies, chosen ONLY from this list: {groups},
 "positions": any of ["veterinarian","technician","assistant","receptionist","manager","other"],
 "titles": specific title words to require in the job title (e.g. "associate","medical director","surgeon","emergency","relief").
If the person asks for 'vets', 'doctors', or 'DVMs' use "veterinarian". Do not invent constraints."""

async def parse_prompt(prompt, groups, model):
    if "ANTHROPIC_API_KEY" not in os.environ:
        sys.exit("--prompt needs ANTHROPIC_API_KEY set (or use --state/--city/--hospital/--group/--position flags instead).")
    async with httpx.AsyncClient() as c:
        r = await c.post("https://api.anthropic.com/v1/messages", timeout=60, headers={
            "x-api-key": os.environ["ANTHROPIC_API_KEY"], "anthropic-version": "2023-06-01", "content-type": "application/json"},
            json={"model": model, "max_tokens": 600, "system": PARSE_SYS.format(groups=json.dumps(groups)),
                  "messages": [{"role": "user", "content": prompt}]})
    try:
        return json.loads(re.search(r"\{.*\}", r.json()["content"][0]["text"], re.S).group(0))
    except Exception:
        sys.exit(f"Could not parse the prompt into filters. API said: {r.text[:300]}")

# ---------------------------------------------------------------- networking
class Fetcher:
    def __init__(self, client, per_host_delay, respect_robots):
        self.c, self.delay, self.robots_on = client, per_host_delay, respect_robots
        self.last, self.locks, self.robots = {}, {}, {}
    async def allowed(self, url):
        if not self.robots_on: return True
        p = urlparse(url); base = f"{p.scheme}://{p.netloc}"
        if base not in self.robots:
            rp = robotparser.RobotFileParser()
            try:
                r = await self.c.get(base + "/robots.txt", timeout=10)
                rp.parse(r.text.splitlines() if r.status_code == 200 else [])
            except Exception: rp.parse([])
            self.robots[base] = rp
        return self.robots[base].can_fetch(UA, url)
    async def get(self, url):
        host = urlparse(url).netloc
        lock = self.locks.setdefault(host, asyncio.Lock())
        async with lock:
            wait = self.delay - (time.time() - self.last.get(host, 0))
            if wait > 0: await asyncio.sleep(wait)
            try:
                if not await self.allowed(url): return None, "robots"
                r = await self.c.get(url)
                self.last[host] = time.time()
                if r.status_code != 200 or "html" not in r.headers.get("content-type", "html"):
                    return None, f"http{r.status_code}"
                return r, "ok"
            except Exception as e:
                self.last[host] = time.time()
                return None, type(e).__name__

LLM_PROMPT = """Extract every staff member from this veterinary hospital web page text.
Return ONLY a JSON array of {"name":"","position":"","email":"","phone":""}. Return [] if none. Use the exact job title shown."""

async def llm_extract(client, text, model):
    try:
        r = await client.post("https://api.anthropic.com/v1/messages", timeout=60, headers={
            "x-api-key": os.environ["ANTHROPIC_API_KEY"], "anthropic-version": "2023-06-01", "content-type": "application/json"},
            json={"model": model, "max_tokens": 2000, "messages": [{"role": "user", "content": LLM_PROMPT + "\n\n" + text[:14000]}]})
        return json.loads(re.search(r"\[.*\]", r.json()["content"][0]["text"], re.S).group(0))
    except Exception: return []

# ---------------------------------------------------------------- crawl one site
async def crawl_site(row, fx, args, F, llm_client, sem):
    async with sem:
        seed, domain = row["seed_url"], row["domain"]
        want = F["positions"]
        res = dict(domain=domain, seed=seed, group=row["group"], status="ok", scan=want, people=[], hospital="", location="", state="", city="")
        r, st = await fx.get(seed)
        if not r:
            alt = seed.replace("https://", "https://www.") if "www." not in seed else seed.replace("www.", "")
            r, st2 = await fx.get(alt)
            if not r: res["status"] = st; return res
            seed = alt
        home = r
        if row["kind"] == "page":  # direct staff page: fetch site root for hospital name/location/contact
            p = urlparse(str(r.url)); rr, _ = await fx.get(f"{p.scheme}://{p.netloc}/")
            if rr: home = rr
        soup0 = BeautifulSoup(home.text, "lxml")
        clinic = site_name(soup0, domain)
        loc = find_location(soup0)
        site_phone, site_email = site_contact(soup0)
        res.update(hospital=clinic, location=loc_str(loc), state=loc.get("state", ""), city=loc.get("city", ""),
                   site_phone=site_phone, site_email=site_email)
        if not hospital_ok(F, clinic, domain): res["status"] = "filtered_hospital"; return res
        if location_ok(F, loc) is False: res["status"] = "filtered_location"; return res

        pages = [(seed, r.text)]
        visited = {seed}
        if row["kind"] == "site":
            links = [l for l in find_team_links(soup0, str(home.url)) if l not in visited]
            if not links: links = [urljoin(str(home.url), p) for p in COMMON_PATHS]
        else:
            links = [l for l in find_team_links(BeautifulSoup(r.text, "lxml"), str(r.url))
                     if re.search(r"(team|staff|doctor|veterinarian)", l, re.I)][:2]
        for u in links[: args.max_pages]:
            if u in visited: continue
            visited.add(u)
            rr, _ = await fx.get(u)
            if rr: pages.append((u, rr.text))
        for u, html in pages:
            pp = extract_people(html, want)
            if not pp and args.llm and re.search(r"(team|staff|doctor|veterinarian)", u, re.I):
                text = clean(BeautifulSoup(html, "lxml").get_text(" "))
                for d in await llm_extract(llm_client, text, args.model):
                    if d.get("name"):
                        cat = classify(d.get("position", "")) or "veterinarian"
                        if cat in want:
                            pp.append(dict(name=re.sub(r"^Dr\.?\s+", "", d["name"]), position=d.get("position") or cat.title(),
                                           category=cat, email=d.get("email", ""), phone=d.get("phone", ""), source="llm"))
            for p in pp:
                res["people"].append(dict(p, source_url=u))
        if not res["people"]: res["status"] = "no_staff_found"
        return res

# ---------------------------------------------------------------- state & output
def load_state():
    d = {}
    if os.path.exists(STATE):
        for line in open(STATE):
            try: x = json.loads(line); d[x["seed"]] = x
            except Exception: pass
    return d

COLS = ["Name", "Position", "Location", "Hospital Name", "Email Address", "Phone Number", "Source URL", "Contact Type"]

def build_rows(state, F, hospital_only=False):
    rows, seen, unknown_loc = [], set(), 0
    for res in state.values():
        if not hospital_ok(F, res.get("hospital", ""), res["domain"]): continue
        lk = location_ok(F, dict(city=res.get("city", ""), state=res.get("state", "")))
        if lk is False: continue
        if lk is None: unknown_loc += 1; continue
        if F["groups"] and not any(g in res.get("group", "").lower() or res.get("group", "").lower() in g for g in F["groups"]): continue
        for p in res["people"]:
            if not person_ok(F, p): continue
            key = (alnum(p["name"]), res["domain"].removeprefix("www."))
            if key in seen: continue
            seen.add(key)
            email, phone = ("", "") if hospital_only else (p.get("email", ""), p.get("phone", ""))
            scope = "Individual" if (email or phone) else "Hospital"
            rows.append({"Name": p["name"], "Position": p["position"], "Location": res.get("location", ""),
                         "Hospital Name": res.get("hospital", ""),
                         "Email Address": email or res.get("site_email", ""), "Phone Number": phone or res.get("site_phone", ""),
                         "Source URL": p["source_url"],
                         "Contact Type": ("Individual" if (email and phone) else "Mixed" if (email or phone) else "Hospital general")})
    rows.sort(key=lambda r: (r["Location"], r["Hospital Name"], r["Name"]))
    return rows, unknown_loc

def write_outputs(state, F, hospital_only=False):
    rows, unknown = build_rows(state, F, hospital_only)
    with open("roster.csv", "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=COLS); w.writeheader(); w.writerows(rows)
    errs = [(r["domain"], r["status"]) for r in state.values() if r["status"] not in ("ok", "no_staff_found") and not r["status"].startswith("filtered")]
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font
        wb = Workbook(); ws = wb.active; ws.title = "Roster"; ws.append(COLS)
        for c in ws[1]: c.font = Font(bold=True)
        for r in rows: ws.append([r[c] for c in COLS])
        for i, r in enumerate(rows, start=2):
            ws.cell(i, 7).hyperlink = r["Source URL"]; ws.cell(i, 7).style = "Hyperlink"
        ws.freeze_panes = "A2"; ws.auto_filter.ref = ws.dimensions
        for col, w in zip("ABCDEFGH", (26, 28, 22, 34, 32, 16, 60, 16)): ws.column_dimensions[col].width = w
        s2 = wb.create_sheet("Filters used"); s2.append(["Filter", "Value"])
        for k, v in F.items(): s2.append([k, ", ".join(v) if v else "(none)"])
        s3 = wb.create_sheet("Crawl issues"); s3.append(["Domain", "Status"])
        for e in errs: s3.append(list(e))
        wb.save("roster.xlsx")
    except ImportError: pass
    print(f"Wrote {len(rows)} people to roster.xlsx / roster.csv. {len(errs)} sites had fetch problems; "
          f"{unknown} sites skipped from output because their location couldn't be determined.", file=sys.stderr)

def default_sites_path():
    here = os.path.dirname(os.path.abspath(__file__))
    for cand in (os.path.join(here, "data", "sites.csv"), os.path.join(here, "..", "assets", "sites.csv"),
                 os.path.join(here, "sites.csv"), "sites.csv"):
        if os.path.exists(cand): return cand
    return "sites.csv"

def split(v): return [x.strip() for x in (v or "").split(",") if x.strip()]

async def main():
    ap = argparse.ArgumentParser(description="Vet staff roster crawler with prompt-based filtering")
    ap.add_argument("--sites", default=default_sites_path(),
                    help="seed site table (default: data/sites.csv next to this script)")
    ap.add_argument("--prompt", help='plain-English filter, e.g. "technicians at VetCor hospitals in Ohio" (needs ANTHROPIC_API_KEY)')
    ap.add_argument("--state", help="comma list, e.g. OH,MI or Ohio"); ap.add_argument("--city", help="comma list")
    ap.add_argument("--hospital", help="comma list of hospital-name fragments")
    ap.add_argument("--group", help="comma list of parent companies, e.g. NVA,VetCor")
    ap.add_argument("--position", help="comma list: veterinarian,technician,assistant,receptionist,manager,other (default veterinarian)")
    ap.add_argument("--title", help="comma list of words the job title must contain, e.g. associate,surgeon")
    ap.add_argument("--limit", type=int); ap.add_argument("--concurrency", type=int, default=20)
    ap.add_argument("--delay", type=float, default=1.0, help="seconds between hits to one host")
    ap.add_argument("--max-pages", type=int, default=5)
    ap.add_argument("--hospital-contact-only", action="store_true",
                    help="privacy mode: never output individual emails/phones, only the hospital's general contact")
    ap.add_argument("--llm", action="store_true", help="AI page-reading fallback when the pattern parser finds nobody")
    ap.add_argument("--model", default="claude-haiku-5-5"); ap.add_argument("--ignore-robots", action="store_true")
    args = ap.parse_args()

    rows = [r for r in csv.DictReader(open(args.sites, newline="")) if r["domain"].lower() not in SKIP_DOMAINS]
    groups = sorted({r["group"] for r in rows})
    f = dict(states=[], cities=[], hospitals=[], groups=[], positions=[], titles=[])
    if args.prompt:
        parsed = await parse_prompt(args.prompt, groups, args.model)
        for k in f: f[k] += [str(x) for x in parsed.get(k, [])]
    f["states"] += split(args.state); f["cities"] += split(args.city); f["hospitals"] += split(args.hospital)
    f["groups"] += split(args.group); f["positions"] += split(args.position); f["titles"] += split(args.title)
    F = compile_filters(f)
    print("Filters:", json.dumps(F), file=sys.stderr)

    if F["groups"]:
        rows = [r for r in rows if any(g in r["group"].lower() or r["group"].lower() in g for g in F["groups"])]
    if args.limit: rows = rows[: args.limit]
    state = load_state()
    def needs_crawl(r):
        s = state.get(r["seed_url"])
        if not s: return True
        if s["status"].startswith("filtered"): return True       # re-evaluate under new filters
        return not set(F["positions"]) <= set(s.get("scan", ["veterinarian"]))
    todo = [r for r in rows if needs_crawl(r)]
    print(f"{len(rows)} sites match the group filter, {len(todo)} to crawl", file=sys.stderr)

    sem = asyncio.Semaphore(args.concurrency)
    async with httpx.AsyncClient(headers={"User-Agent": UA}, follow_redirects=True, timeout=20,
                                 limits=httpx.Limits(max_connections=args.concurrency * 2)) as client:
        fx = Fetcher(client, args.delay, not args.ignore_robots)
        llm_client = httpx.AsyncClient() if args.llm else None
        n = 0
        with open(STATE, "a") as sf:
            tasks = [asyncio.create_task(crawl_site(r, fx, args, F, llm_client, sem)) for r in todo]
            for fut in asyncio.as_completed(tasks):
                res = await fut
                sf.write(json.dumps(res) + "\n"); sf.flush(); state[res["seed"]] = res
                n += 1
                if n % 25 == 0: print(f"  {n}/{len(todo)} done", file=sys.stderr)
        if llm_client: await llm_client.aclose()
    write_outputs({k: v for k, v in state.items() if any(k == r["seed_url"] for r in rows)}, F, args.hospital_contact_only)

if __name__ == "__main__":
    asyncio.run(main())
