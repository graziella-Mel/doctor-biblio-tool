import streamlit as st
import io
import os
import time
import random
import re
from datetime import datetime, timezone
import requests

from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment

BASE_URL = "https://api.semanticscholar.org/graph/v1"


# -----------------------
# Rate-limited S2 client
# -----------------------
class S2Client:
    def __init__(self, apiKey=None, minIntervalSec=1.05, timeoutSec=30):
        self.apiKey = apiKey
        self.minIntervalSec = minIntervalSec
        self.timeoutSec = timeoutSec
        self._lastRequestTs = 0.0
        self.session = requests.Session()

    def _sleepIfNeeded(self):
        now = time.time()
        elapsed = now - self._lastRequestTs
        if elapsed < self.minIntervalSec:
            time.sleep(self.minIntervalSec - elapsed)

    def get(self, url, params=None, maxRetries=6):
        headers = {"x-api-key": self.apiKey} if self.apiKey else {}

        for attempt in range(maxRetries):
            self._sleepIfNeeded()
            resp = self.session.get(url, params=params, headers=headers, timeout=self.timeoutSec)
            self._lastRequestTs = time.time()

            if resp.status_code == 429:
                retryAfter = resp.headers.get("Retry-After")
                waitSec = float(retryAfter) if retryAfter else (1.5 + attempt * 1.0)
                time.sleep(waitSec + random.uniform(0, 0.25))
                continue

            if 500 <= resp.status_code < 600:
                time.sleep((1.0 + attempt) + random.uniform(0, 0.25))
                continue

            if not resp.ok:
                raise RuntimeError(f"HTTP {resp.status_code}\nURL: {resp.url}\nResponse: {resp.text}")

            return resp

        raise RuntimeError(f"Request failed after {maxRetries} retries.\nURL: {url}")


# -----------------------
# Helpers
# -----------------------
def sanitizeFilename(text):
    text = (text or "").strip()
    text = re.sub(r"[\\/*?:\"<>|]+", "_", text)
    text = re.sub(r"\s+", " ", text)
    return text[:160]


def joinList(x, sep="; "):
    if not x:
        return ""
    if isinstance(x, str):
        return x
    try:
        return sep.join([str(i) for i in x if i is not None])
    except Exception:
        return str(x)


def safeGet(d, key, default=None):
    return d.get(key, default) if isinstance(d, dict) else default


def normalize_str(x: str) -> str:
    return (x or "").strip().lower()


def autoFitColumns(ws, maxWidth=90):
    for col in ws.columns:
        colLetter = get_column_letter(col[0].column)
        maxLen = 0
        for cell in col:
            val = "" if cell.value is None else str(cell.value)
            maxLen = max(maxLen, len(val))
        ws.column_dimensions[colLetter].width = min(maxLen + 2, maxWidth)


def mean(xs):
    return (sum(xs) / len(xs)) if xs else ""


def median(xs):
    if not xs:
        return ""
    xs2 = sorted(xs)
    n = len(xs2)
    mid = n // 2
    if n % 2 == 1:
        return xs2[mid]
    return (xs2[mid - 1] + xs2[mid]) / 2


# -----------------------
# Semantic Scholar API calls
# -----------------------
def searchAuthorByName(s2Client, name, limit=5):
    url = f"{BASE_URL}/author/search"
    params = {
        "query": name,
        "limit": limit,
        "fields": "authorId,name,url,paperCount,citationCount,hIndex"
    }
    resp = s2Client.get(url, params=params)
    return resp.json().get("data", [])


def getAuthorPapers(s2Client, authorId, batchSize=100, maxPapers=None):
    """
    Pull author papers (paginated).
    If maxPapers is set, stop after collecting that many unique papers.
    """
    fields = ",".join([
        "paperId",
        "title",
        "year",
        "venue",
        "publicationVenue",
        "publicationTypes",
        "citationCount",
        "referenceCount",
        "isOpenAccess",
        "openAccessPdf",
        "externalIds",
        "url",
        "fieldsOfStudy",
        "s2FieldsOfStudy",
        "abstract",
        "authors.authorId",
        "authors.name",
    ])

    allPapers = []
    seenPaperIds = set()
    offset = 0

    while True:
        url = f"{BASE_URL}/author/{authorId}/papers"
        params = {"limit": batchSize, "offset": offset, "fields": fields}

        resp = s2Client.get(url, params=params)
        data = resp.json()
        batch = data.get("data", []) or []

        # Deduplicate by paperId
        for p in batch:
            pid = p.get("paperId")
            if pid and pid not in seenPaperIds:
                seenPaperIds.add(pid)
                allPapers.append(p)

                if isinstance(maxPapers, int) and maxPapers > 0 and len(allPapers) >= maxPapers:
                    return allPapers

        if len(batch) < batchSize:
            break
        offset += batchSize

    return allPapers


# -----------------------
# Bibliometric computations
# -----------------------
def computeAuthorRankAndFlags(paper, authorId=None, authorName=None):
    authors = paper.get("authors", []) or []
    rank = None

    if authorId is not None:
        for i, a in enumerate(authors):
            if a.get("authorId") == authorId:
                rank = i + 1
                break

    if rank is None and authorName:
        target = authorName.lower()
        for i, a in enumerate(authors):
            if (a.get("name") or "").lower() == target:
                rank = i + 1
                break

    n = len(authors)
    isFirst = (rank == 1) if rank is not None else False
    isLast = (rank == n) if (rank is not None and n > 0) else False
    authorShare = (1.0 / n) if n > 0 else None

    return rank, n, isFirst, isLast, authorShare


def extractVenueName(paper):
    v = paper.get("venue")
    if isinstance(v, str) and v.strip():
        return v.strip()

    pv = paper.get("publicationVenue")
    if isinstance(pv, dict):
        name = pv.get("name") or pv.get("id") or ""
        return str(name).strip()

    return ""


def extractVenueType(paper):
    pt = paper.get("publicationTypes")
    if isinstance(pt, list) and pt:
        return joinList(pt, sep="; ")
    if isinstance(pt, str):
        return pt
    return ""


def extractDOI(externalIds):
    if not isinstance(externalIds, dict):
        return ""
    return (externalIds.get("DOI") or externalIds.get("doi") or "").strip()


def extractPMID(externalIds):
    if not isinstance(externalIds, dict):
        return ""
    val = externalIds.get("PubMed") or externalIds.get("PMID") or externalIds.get("pmid") or ""
    return str(val).strip()


def extractArxivId(externalIds):
    if not isinstance(externalIds, dict):
        return ""
    val = externalIds.get("ArXiv") or externalIds.get("arxiv") or ""
    return str(val).strip()


def extractCorpusId(externalIds):
    if not isinstance(externalIds, dict):
        return ""
    val = externalIds.get("CorpusId") or externalIds.get("corpusId") or ""
    return str(val).strip()


# -----------------------
# Candidate filtering helpers
# -----------------------
def filterCandidatesByAffiliationSubstring(candidates, query, allowMissingAffiliations=True):
    if not candidates:
        return []

    # Accept str or list[str] for query; normalize to list
    if isinstance(query, str):
        queries = [q.strip() for q in [query] if q and q.strip()]
    else:
        try:
            queries = [str(q).strip() for q in query if str(q).strip()]
        except Exception:
            queries = []

    if not queries:
        return list(candidates)

    ql = [q.lower() for q in queries]
    out = []
    for a in candidates:
        affs = a.get("affiliations") or []
        if not affs:
            if allowMissingAffiliations:
                out.append(a)
            continue
        joined = "; ".join([str(x) for x in affs]).lower()
        if any(q in joined for q in ql):
            out.append(a)
    return out


"""ORCID integration removed."""


# -----------------------
# PubMed search (lightweight)
# -----------------------
# PubMed helper removed due to low utility in results


# -----------------------
# Excel Export (bytes)
# -----------------------
def exportToExcelBytes(author, rows, summary, coAuthorsAgg, retrievalIso):
    wb = Workbook()

    headerFont = Font(bold=True)
    wrap = Alignment(vertical="top", wrap_text=True)

    # Sheet 1: Publications
    ws = wb.active
    ws.title = "Publications"

    headers = [
        "index",
        "paperId",
        "title",
        "year",
        "venueName",
        "venueType",
        "citationCount",
        "referenceCount",
        "isOpenAccess",
        "openAccessPdfUrl",
        "paperUrl",
        "doi",
        "pmid",
        "arxivId",
        "corpusId",
        "fieldsOfStudy",
        "s2FieldsOfStudy",
        "abstract",
        "rankOfAuthor",
        "numAuthors",
        "isFirstAuthor",
        "isLastAuthor",
        "authorShare",
        "coAuthorCountExclSelf",
        "coAuthorsExclSelf",
        "authors",
        "dataSource",
        "retrievalDateUtc",
    ]
    ws.append(headers)

    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = headerFont
        cell.alignment = Alignment(vertical="center", wrap_text=True)

    for r in rows:
        ws.append([r.get(h, "") for h in headers])

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{ws.max_row}"

    for colName in ["title", "abstract", "coAuthorsExclSelf", "authors"]:
        if colName in headers:
            idx = headers.index(colName) + 1
            for row in range(2, ws.max_row + 1):
                ws.cell(row=row, column=idx).alignment = wrap

    autoFitColumns(ws, maxWidth=90)

    # Sheet 2: Summary
    ws2 = wb.create_sheet("Summary")
    ws2.append(["metric", "value"])
    ws2["A1"].font = headerFont
    ws2["B1"].font = headerFont

    summaryPairs = [
        ("authorName", author.get("name", "")),
        ("authorId", author.get("authorId", "")),
        ("authorProfileUrl", author.get("url", "")),
        ("affiliations", joinList(author.get("affiliations", []) or [], sep="; ")),
        ("paperCountInProfile", author.get("paperCount", "")),
        ("citationCountInProfile", author.get("citationCount", "")),
        ("hIndexInProfile", author.get("hIndex", "")),
        ("papersReturned", summary["papersReturned"]),
        ("firstPublicationYear", summary["firstYear"]),
        ("latestPublicationYear", summary["latestYear"]),
        ("careerLengthYears", summary["careerLengthYears"]),
        ("totalCitationsReturned", summary["totalCitations"]),
        ("meanCitationsPerPaper", summary["meanCitations"]),
        ("medianCitationsPerPaper", summary["medianCitations"]),
        ("totalReferencesReturned", summary["totalReferences"]),
        ("meanReferencesPerPaper", summary["meanReferences"]),
        ("openAccessPaperCount", summary["openAccessCount"]),
        ("openAccessShare", summary["openAccessShare"]),
        ("firstAuthorPapers", summary["firstAuthorCount"]),
        ("lastAuthorPapers", summary["lastAuthorCount"]),
        ("meanAuthorRank", summary["meanRank"]),
        ("meanNumAuthors", summary["meanNumAuthors"]),
        ("dataSource", "Semantic Scholar Graph API"),
        ("retrievalDateUtc", retrievalIso),
    ]

    # Optional: provenance note for merged exports
    if "provenanceNote" in summary:
        summaryPairs.append(("provenanceNote", summary["provenanceNote"]))

    for k, v in summaryPairs:
        ws2.append([k, v])

    autoFitColumns(ws2, maxWidth=80)

    # Sheet 3: CoAuthors
    ws3 = wb.create_sheet("CoAuthors")
    ws3.append(["coAuthorName", "coAuthorId", "coAuthoredPaperCount"])
    for c in range(1, 4):
        ws3.cell(row=1, column=c).font = headerFont

    for item in coAuthorsAgg:
        ws3.append([item["name"], item["authorId"], item["count"]])

    ws3.freeze_panes = "A2"
    ws3.auto_filter.ref = f"A1:C{ws3.max_row}"
    autoFitColumns(ws3, maxWidth=60)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# -----------------------
# Public functions for Streamlit
# -----------------------
def getS2Client():
    # Prefer env var; Streamlit Cloud can set secrets as env or you can wire st.secrets in app.py
    apiKey = st.secrets.get("S2_API_KEY", None)
    return S2Client(apiKey=apiKey, minIntervalSec=1.05)


def getCandidates(name, limit=5):
    s2 = getS2Client()
    return searchAuthorByName(s2, name, limit=limit)


def buildBibliometricsExcel(author, maxPapers=None):
    """
    Returns: (excelBytes, filename, rowsPreview, summary, coAuthorsAgg)
    """
    s2 = getS2Client()
    authorId = author["authorId"]
    authorName = author.get("name") or ""

    retrievalIso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    papers = getAuthorPapers(s2, authorId, batchSize=100, maxPapers=maxPapers)

    rows = []
    coAuthorCounts = {}  # (coAuthorId, coAuthorName) -> count
    years = []
    citationCounts = []
    referenceCounts = []
    ranks = []
    numAuthorsList = []
    firstAuthorCount = 0
    lastAuthorCount = 0
    openAccessCount = 0

    for i, p in enumerate(papers, start=1):
        title = p.get("title") or "Untitled"
        year = p.get("year")
        venueName = extractVenueName(p)
        venueType = extractVenueType(p)

        citationCount = p.get("citationCount")
        referenceCount = p.get("referenceCount")

        isOpenAccess = bool(p.get("isOpenAccess")) if p.get("isOpenAccess") is not None else False
        openAccessPdf = p.get("openAccessPdf") or {}
        openAccessPdfUrl = safeGet(openAccessPdf, "url", "")

        externalIds = p.get("externalIds") or {}
        doi = extractDOI(externalIds)
        pmid = extractPMID(externalIds)
        arxivId = extractArxivId(externalIds)
        corpusId = extractCorpusId(externalIds)

        fieldsOfStudy = joinList(p.get("fieldsOfStudy") or [], sep="; ")

        s2fos = p.get("s2FieldsOfStudy") or []
        if isinstance(s2fos, list):
            s2FieldsOfStudy = "; ".join(
                [(x.get("category") or x.get("name") or "").strip() for x in s2fos if isinstance(x, dict)]
            ).strip("; ").strip()
        else:
            s2FieldsOfStudy = ""

        abstract = (p.get("abstract") or "").strip()

        authors = p.get("authors") or []
        authorNamesAll = [a.get("name", "Unknown") for a in authors]
        authorsStr = ", ".join(authorNamesAll)

        rank, nAuthors, isFirst, isLast, authorShare = computeAuthorRankAndFlags(
            p, authorId=authorId, authorName=authorName
        )

        coAuthorsExclSelf = []
        for a in authors:
            aId = a.get("authorId")
            aName = a.get("name", "Unknown")
            if aId == authorId:
                continue
            coAuthorsExclSelf.append(aName)
            key = (aId, aName)
            coAuthorCounts[key] = coAuthorCounts.get(key, 0) + 1

        coAuthorsExclSelfStr = ", ".join(coAuthorsExclSelf)
        coAuthorCountExclSelf = len(coAuthorsExclSelf)

        paperUrl = p.get("url") or ""

        rows.append({
            "index": i,
            "paperId": p.get("paperId", ""),
            "title": title,
            "year": year if year is not None else "",
            "venueName": venueName,
            "venueType": venueType,
            "citationCount": citationCount if citationCount is not None else "",
            "referenceCount": referenceCount if referenceCount is not None else "",
            "isOpenAccess": isOpenAccess,
            "openAccessPdfUrl": openAccessPdfUrl,
            "paperUrl": paperUrl,
            "doi": doi,
            "pmid": pmid,
            "arxivId": arxivId,
            "corpusId": corpusId,
            "fieldsOfStudy": fieldsOfStudy,
            "s2FieldsOfStudy": s2FieldsOfStudy,
            "abstract": abstract,
            "rankOfAuthor": rank if rank is not None else "",
            "numAuthors": nAuthors,
            "isFirstAuthor": bool(isFirst),
            "isLastAuthor": bool(isLast),
            "authorShare": round(authorShare, 6) if isinstance(authorShare, float) else "",
            "coAuthorCountExclSelf": coAuthorCountExclSelf,
            "coAuthorsExclSelf": coAuthorsExclSelfStr,
            "authors": authorsStr,
            "dataSource": "Semantic Scholar Graph API",
            "retrievalDateUtc": retrievalIso,
        })

        if isinstance(year, int):
            years.append(year)
        if isinstance(citationCount, int):
            citationCounts.append(citationCount)
        if isinstance(referenceCount, int):
            referenceCounts.append(referenceCount)
        if isinstance(rank, int):
            ranks.append(rank)
        if isinstance(nAuthors, int) and nAuthors > 0:
            numAuthorsList.append(nAuthors)

        if isFirst:
            firstAuthorCount += 1
        if isLast:
            lastAuthorCount += 1
        if isOpenAccess:
            openAccessCount += 1

    # Sort rows: newest first; blank years at bottom
    def sortKey(r):
        y = r.get("year")
        # Put valid years first (descending), then blanks
        if isinstance(y, int):
            return (-y, r.get("title", ""))
        return (10**9, r.get("title", ""))

    rows.sort(key=sortKey)

    coAuthorsAgg = []
    for (aId, aName), count in coAuthorCounts.items():
        coAuthorsAgg.append({"authorId": aId or "", "name": aName or "", "count": count})
    coAuthorsAgg.sort(key=lambda x: (-x["count"], x["name"]))

    papersReturned = len(rows)
    firstYear = min(years) if years else ""
    latestYear = max(years) if years else ""
    careerLengthYears = (latestYear - firstYear + 1) if (isinstance(firstYear, int) and isinstance(latestYear, int)) else ""

    totalCitations = sum(citationCounts) if citationCounts else ""
    totalReferences = sum(referenceCounts) if referenceCounts else ""

    summary = {
        "papersReturned": papersReturned,
        "firstYear": firstYear,
        "latestYear": latestYear,
        "careerLengthYears": careerLengthYears,
        "totalCitations": totalCitations,
        "meanCitations": round(mean(citationCounts), 4) if citationCounts else "",
        "medianCitations": median(citationCounts),
        "totalReferences": totalReferences,
        "meanReferences": round(mean(referenceCounts), 4) if referenceCounts else "",
        "openAccessCount": openAccessCount,
        "openAccessShare": round(openAccessCount / papersReturned, 6) if papersReturned else "",
        "firstAuthorCount": firstAuthorCount,
        "lastAuthorCount": lastAuthorCount,
        "meanRank": round(mean(ranks), 4) if ranks else "",
        "meanNumAuthors": round(mean(numAuthorsList), 4) if numAuthorsList else "",
    }

    excelBytes = exportToExcelBytes(author, rows, summary, coAuthorsAgg, retrievalIso)

    safeName = sanitizeFilename(f"{authorName}_{authorId}_bibliometrics.xlsx")
    return excelBytes, safeName, rows, summary, coAuthorsAgg, retrievalIso


def _normalize_title(title: str) -> str:
    t = (title or "").strip().lower()
    t = re.sub(r"\s+", " ", t)
    return t


def computeRankForAnySelectedAuthor(paper, targetIds, targetNames):
    authors = paper.get("authors", []) or []
    ranks = []
    for i, a in enumerate(authors):
        aId = a.get("authorId")
        aName = (a.get("name") or "").lower()
        if aId and aId in targetIds:
            ranks.append(i + 1)
        elif aName and aName in targetNames:
            ranks.append(i + 1)
    if not ranks:
        return None, len(authors), False, False, (1.0 / len(authors) if len(authors) > 0 else None)
    n = len(authors)
    rmin = min(ranks)
    isFirst = (rmin == 1)
    isLast = (rmin == n and n > 0)
    authorShare = (1.0 / n) if n > 0 else None
    return rmin, n, isFirst, isLast, authorShare


def buildBibliometricsExcelMerged(authors, maxPapers=None):
    """Merge multiple author profiles into a single bibliometrics workbook with deduped papers."""
    s2 = getS2Client()
    retrievalIso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

    targetIds = [a.get("authorId") for a in (authors or []) if a.get("authorId")]
    targetNames = [(a.get("name") or "").lower() for a in (authors or []) if a.get("name")]

    # Collect all papers across authors with dedup by paperId, then DOI/title fallback
    allPapers = []
    seenPids = set()
    seenAlt = set()

    def alt_key(p):
        ext = p.get("externalIds") or {}
        doi = (extractDOI(ext) or "").strip().lower()
        if doi:
            return f"doi:{doi}"
        return f"title:{_normalize_title(p.get('title') or '')}"

    for a in (authors or []):
        aId = a.get("authorId")
        if not aId:
            continue
        papers = getAuthorPapers(s2, aId, batchSize=100, maxPapers=maxPapers)
        for p in papers:
            pid = p.get("paperId")
            if pid and pid in seenPids:
                continue
            if not pid:
                ak = alt_key(p)
                if ak and ak in seenAlt:
                    continue
            # Mark seen
            if pid:
                seenPids.add(pid)
            else:
                seenAlt.add(alt_key(p))
            allPapers.append(p)

    rows = []
    coAuthorCounts = {}
    years = []
    citationCounts = []
    referenceCounts = []
    ranks = []
    numAuthorsList = []
    firstAuthorCount = 0
    lastAuthorCount = 0
    openAccessCount = 0

    authorNamesDisplay = " + ".join([a.get("name", "") for a in authors])
    authorIdsDisplay = ", ".join(targetIds)

    for i, p in enumerate(allPapers, start=1):
        title = p.get("title") or "Untitled"
        year = p.get("year")
        venueName = extractVenueName(p)
        venueType = extractVenueType(p)

        citationCount = p.get("citationCount")
        referenceCount = p.get("referenceCount")

        isOpenAccess = bool(p.get("isOpenAccess")) if p.get("isOpenAccess") is not None else False
        openAccessPdf = p.get("openAccessPdf") or {}
        openAccessPdfUrl = safeGet(openAccessPdf, "url", "")

        externalIds = p.get("externalIds") or {}
        doi = extractDOI(externalIds)
        pmid = extractPMID(externalIds)
        arxivId = extractArxivId(externalIds)
        corpusId = extractCorpusId(externalIds)

        fieldsOfStudy = joinList(p.get("fieldsOfStudy") or [], sep="; ")

        s2fos = p.get("s2FieldsOfStudy") or []
        if isinstance(s2fos, list):
            s2FieldsOfStudy = "; ".join(
                [(x.get("category") or x.get("name") or "").strip() for x in s2fos if isinstance(x, dict)]
            ).strip("; ").strip()
        else:
            s2FieldsOfStudy = ""

        abstract = (p.get("abstract") or "").strip()

        authorsList = p.get("authors") or []
        authorNamesAll = [a.get("name", "Unknown") for a in authorsList]
        authorsStr = ", ".join(authorNamesAll)

        rank, nAuthors, isFirst, isLast, authorShare = computeRankForAnySelectedAuthor(
            p, targetIds=targetIds, targetNames=targetNames
        )

        coAuthorsExclSelf = []
        for a in authorsList:
            aId = a.get("authorId")
            aName = a.get("name", "Unknown")
            if aId in targetIds or (aName.lower() in targetNames):
                continue
            coAuthorsExclSelf.append(aName)
            key = (aId, aName)
            coAuthorCounts[key] = coAuthorCounts.get(key, 0) + 1

        coAuthorsExclSelfStr = ", ".join(coAuthorsExclSelf)
        coAuthorCountExclSelf = len(coAuthorsExclSelf)

        paperUrl = p.get("url") or ""

        rows.append({
            "index": i,
            "paperId": p.get("paperId", ""),
            "title": title,
            "year": year if year is not None else "",
            "venueName": venueName,
            "venueType": venueType,
            "citationCount": citationCount if citationCount is not None else "",
            "referenceCount": referenceCount if referenceCount is not None else "",
            "isOpenAccess": isOpenAccess,
            "openAccessPdfUrl": openAccessPdfUrl,
            "paperUrl": paperUrl,
            "doi": doi,
            "pmid": pmid,
            "arxivId": arxivId,
            "corpusId": corpusId,
            "fieldsOfStudy": fieldsOfStudy,
            "s2FieldsOfStudy": s2FieldsOfStudy,
            "abstract": abstract,
            "rankOfAuthor": rank if rank is not None else "",
            "numAuthors": nAuthors,
            "isFirstAuthor": bool(isFirst),
            "isLastAuthor": bool(isLast),
            "authorShare": round(authorShare, 6) if isinstance(authorShare, float) else "",
            "coAuthorCountExclSelf": coAuthorCountExclSelf,
            "coAuthorsExclSelf": coAuthorsExclSelfStr,
            "authors": authorsStr,
            "dataSource": "Semantic Scholar Graph API (merged)",
            "retrievalDateUtc": retrievalIso,
        })

        if isinstance(year, int):
            years.append(year)
        if isinstance(citationCount, int):
            citationCounts.append(citationCount)
        if isinstance(referenceCount, int):
            referenceCounts.append(referenceCount)
        if isinstance(rank, int):
            ranks.append(rank)
        if isinstance(nAuthors, int) and nAuthors > 0:
            numAuthorsList.append(nAuthors)

        if isFirst:
            firstAuthorCount += 1
        if isLast:
            lastAuthorCount += 1
        if isOpenAccess:
            openAccessCount += 1

    def sortKey(r):
        y = r.get("year")
        if isinstance(y, int):
            return (-y, r.get("title", ""))
        return (10**9, r.get("title", ""))

    rows.sort(key=sortKey)

    coAuthorsAgg = []
    for (aId, aName), count in coAuthorCounts.items():
        coAuthorsAgg.append({"authorId": aId or "", "name": aName or "", "count": count})
    coAuthorsAgg.sort(key=lambda x: (-x["count"], x["name"]))

    papersReturned = len(rows)
    firstYear = min(years) if years else ""
    latestYear = max(years) if years else ""
    careerLengthYears = (latestYear - firstYear + 1) if (isinstance(firstYear, int) and isinstance(latestYear, int)) else ""

    totalCitations = sum(citationCounts) if citationCounts else ""
    totalReferences = sum(referenceCounts) if referenceCounts else ""

    summary = {
        "papersReturned": papersReturned,
        "firstYear": firstYear,
        "latestYear": latestYear,
        "careerLengthYears": careerLengthYears,
        "totalCitations": totalCitations,
        "meanCitations": round(mean(citationCounts), 4) if citationCounts else "",
        "medianCitations": median(citationCounts),
        "totalReferences": totalReferences,
        "meanReferences": round(mean(referenceCounts), 4) if referenceCounts else "",
        "openAccessCount": openAccessCount,
        "openAccessShare": round(openAccessCount / papersReturned, 6) if papersReturned else "",
        "firstAuthorCount": firstAuthorCount,
        "lastAuthorCount": lastAuthorCount,
        "meanRank": round(mean(ranks), 4) if ranks else "",
        "meanNumAuthors": round(mean(numAuthorsList), 4) if numAuthorsList else "",
        "provenanceNote": f"Merged from authorIds: {authorIdsDisplay}",
    }

    # Build merged author descriptor
    affs_union = []
    for a in authors:
        for af in (a.get("affiliations") or []):
            if af not in affs_union:
                affs_union.append(af)
    authorMerged = {
        "name": f"{authorNamesDisplay} (merged)",
        "authorId": authorIdsDisplay,
        "url": "",
        "affiliations": affs_union,
        "paperCount": "",
        "citationCount": "",
        "hIndex": "",
    }

    excelBytes = exportToExcelBytes(authorMerged, rows, summary, coAuthorsAgg, retrievalIso)
    safeName = sanitizeFilename(f"merged_{'_'.join(targetIds)}_bibliometrics.xlsx")
    return excelBytes, safeName, rows, summary, coAuthorsAgg, retrievalIso

def enrichCandidates(s2Client, author, samplePapers=30):
    """
    Fetch a small sample of papers for the candidate and compute quick disambiguators.
    This is MUCH better than trying to filter by affiliation text.
    """
    authorId = author.get("authorId")
    if not authorId:
        return {**author, "latestYear": "", "topVenues": "", "topCoauthors": ""}

    papers = getAuthorPapers(s2Client, authorId, batchSize=100, maxPapers=samplePapers)

    years = []
    venueCounts = {}
    coauthorCounts = {}

    for p in papers:
        y = p.get("year")
        if isinstance(y, int):
            years.append(y)

        v = extractVenueName(p)
        if v:
            venueCounts[v] = venueCounts.get(v, 0) + 1

        for a in (p.get("authors") or []):
            aId = a.get("authorId")
            aName = a.get("name") or ""
            if not aName:
                continue
            if aId == authorId:
                continue
            coauthorCounts[aName] = coauthorCounts.get(aName, 0) + 1

    latestYear = max(years) if years else ""
    topVenues = ", ".join([k for k, _ in sorted(venueCounts.items(), key=lambda x: (-x[1], x[0]))[:3]])
    topCoauthors = ", ".join([k for k, _ in sorted(coauthorCounts.items(), key=lambda x: (-x[1], x[0]))[:3]])

    return {
        **author,
        "latestYear": latestYear,
        "topVenues": topVenues,
        "topCoauthors": topCoauthors,
        "enrichedSampleSize": len(papers),
    }

