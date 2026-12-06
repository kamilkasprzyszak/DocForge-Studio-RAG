import asyncio
import io
import json
import os
import re
import time
import uuid
from collections import deque
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from urllib.parse import urljoin, urlparse, urlunparse

import httpx
import markdown2
from bs4 import BeautifulSoup, Tag
from docx import Document as DocxDocument
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, Response
from markdownify import MarkdownConverter
from pydantic import BaseModel
from pypdf import PdfReader

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "output_manuals"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

app = FastAPI(title="DocForge Studio — Ekstraktor Manuali pod AI & RAG")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# Ignorowane katalogi przy skanowaniu lokalnych folderów kodu
IGNORED_DIRS = {
    ".git", ".svn", ".hg", "node_modules", ".venv", "venv", "env",
    "__pycache__", ".idea", ".vscode", "dist", "build", "target",
    ".next", ".nuxt", "coverage", "bin", "obj", "output_manuals"
}

CODE_EXTENSIONS = {
    ".py": "python",
    ".pine": "pinescript",
    ".mq5": "cpp",
    ".mq4": "cpp",
    ".mqh": "cpp",
    ".js": "javascript",
    ".mjs": "javascript",
    ".cjs": "javascript",
    ".ts": "typescript",
    ".tsx": "tsx",
    ".jsx": "jsx",
    ".sol": "solidity",
    ".rs": "rust",
    ".go": "go",
    ".java": "java",
    ".cs": "csharp",
    ".cpp": "cpp",
    ".c": "c",
    ".h": "c",
    ".hpp": "cpp",
    ".php": "php",
    ".rb": "ruby",
    ".swift": "swift",
    ".kt": "kotlin",
    ".lua": "lua",
    ".r": "r",
    ".sql": "sql",
    ".sh": "bash",
    ".bash": "bash",
    ".ps1": "powershell",
    ".bat": "batch",
    ".json": "json",
    ".yaml": "yaml",
    ".yml": "yaml",
    ".toml": "toml",
    ".ini": "ini",
    ".cfg": "ini",
    ".xml": "xml",
    ".html": "html",
    ".css": "css",
    ".scss": "scss",
    ".graphql": "graphql",
    ".proto": "protobuf",
}

DOC_TEXT_EXTENSIONS = {".md", ".mdx", ".txt", ".rst", ".csv"}

# Stan sesji roboczej ("koszyk źródeł wiedzy")
STATE = {
    "project_name": "manual_ai",
    "chunk_size": 1600,
    "chunk_overlap": 150,
    "sources": [],  # lista słowników: {id, type, title, origin, chars, content, created_at, enabled}
}

# Aktywne zadania crawlowania w tle
JOBS: Dict[str, dict] = {}


# =====================================================================
# KONWERSJA HTML -> CZYSTY MARKDOWN (Z ZACHOWANIEM KODU I TABEL)
# =====================================================================
class CleanDocMarkdownConverter(MarkdownConverter):
    """Konwerter HTML -> Markdown wykrywający języki bloków kodu (<pre><code>)."""

    def convert_pre(self, el: Tag, text: str, parent_tags: set) -> str:
        if not text:
            return ""
        lang = ""
        # Szukamy klasy języka na <pre>, <code> lub rodzicu
        candidates = [el]
        code_el = el.find("code")
        if code_el:
            candidates.insert(0, code_el)
        if el.parent and isinstance(el.parent, Tag):
            candidates.append(el.parent)

        for cand in candidates:
            classes = cand.get("class") or []
            if isinstance(classes, str):
                classes = classes.split()
            data_lang = cand.get("data-language") or cand.get("data-lang") or cand.get("lang")
            if data_lang and isinstance(data_lang, str):
                lang = data_lang.strip().lower()
                break
            for cls in classes:
                m = re.search(r"(?:language-|lang-|highlight-source-)([a-zA-Z0-9_+-]+)", cls)
                if m:
                    lang = m.group(1).lower()
                    break
            if lang:
                break

        raw_code = el.get_text()
        # Usuwamy puste linie z brzegów, ale zachowujemy wcięcia wewnątrz kodu
        raw_code = raw_code.strip("\r\n")
        if not raw_code.strip():
            return ""
        fence = "````" if "```" in raw_code else "```"
        return f"\n\n{fence}{lang}\n{raw_code}\n{fence}\n\n"


NOISE_SELECTORS = [
    "nav", "aside", "footer", "script", "style", "noscript", "iframe", "svg",
    "form", "button", "[role='navigation']", "[role='banner']", "[role='contentinfo']",
    ".sidebar", ".nav", ".navbar", ".menu", ".toc", ".table-of-contents",
    ".breadcrumbs", ".breadcrumb", ".pagination", ".pagination-nav",
    ".cookie-banner", ".cookie-consent", ".edit-this-page", ".theme-doc-sidebar-container",
    ".theme-doc-toc-desktop", ".theme-doc-toc-mobile", ".theme-doc-footer",
    ".next-prev", ".doc-footer", "#sidebar", "#toc", "#navbar", ".header-anchor",
    ".hash-link", ".anchor-link", ".copy-button", ".clipboard-button"
]


def html_to_clean_markdown(html: str, url: str) -> Tuple[str, str]:
    """Zwraca (tytuł_strony, czysty_markdown)."""
    soup = BeautifulSoup(html, "lxml")

    page_title = ""
    if soup.title and soup.title.string:
        page_title = soup.title.string.strip()

    # Usuwamy elementy nawigacyjne i szum
    for selector in NOISE_SELECTORS:
        for tag in soup.select(selector):
            tag.decompose()

    # Usuwamy nagłówek strony <header>, chyba że jest wewnątrz <article> i zawiera <h1>
    for hdr in soup.find_all("header"):
        if not hdr.find("h1"):
            hdr.decompose()

    # Wybieramy główny kontener z treścią dokumentacji
    main_candidates = [
        soup.select_one("article"),
        soup.select_one("main"),
        soup.select_one("[role='main']"),
        soup.select_one(".markdown-body"),
        soup.select_one(".markdown"),
        soup.select_one(".prose"),
        soup.select_one(".doc-content"),
        soup.select_one(".content"),
        soup.select_one("#content"),
        soup.body,
    ]
    main_el = next((c for c in main_candidates if c is not None), soup)

    if not page_title:
        h1 = main_el.find("h1")
        if h1:
            page_title = h1.get_text(" ", strip=True)

    # Zamiana względnych linków na bezwzględne
    for a in main_el.find_all("a", href=True):
        href = a["href"].strip()
        if href.startswith("#") or href.startswith("javascript:"):
            a.unwrap()
        else:
            a["href"] = urljoin(url, href)

    # Usuwamy obrazki dekoracyjne / base64 (oszczędność tokenów dla AI)
    for img in main_el.find_all("img"):
        alt = (img.get("alt") or "").strip()
        src = (img.get("src") or "").strip()
        if src.startswith("data:") or not alt:
            img.decompose()

    md = CleanDocMarkdownConverter(
        heading_style="ATX",
        bullets="-",
        strip=["img"],
    ).convert_soup(main_el)

    # Czyszczenie nadmiarowych pustych linii i artefaktów linków kotwic (#)
    md = re.sub(r"\[#\]\([^)]*\)", "", md)
    md = re.sub(r"[ \t]+\n", "\n", md)
    md = re.sub(r"\n{3,}", "\n\n", md).strip()

    return page_title or url, md


# =====================================================================
# INTELIGENTNY CHUNKING POD RAG (Z OCHRONĄ BLOKÓW KODU I NAGŁÓWKAMI)
# =====================================================================
def tokenize_markdown_preserving_code(text: str) -> List[Tuple[str, bool]]:
    """Dzieli tekst na segmenty (treść, czy_kod), nigdy nie rozrywając bloków ```...```."""
    pattern = re.compile(r"(^`{3,4}[^\n]*\n[\s\S]*?\n`{3,4}[ \t]*$)", re.MULTILINE)
    parts = pattern.split(text)
    result = []
    for part in parts:
        if not part:
            continue
        is_code = bool(re.match(r"^`{3,4}", part.strip()))
        result.append((part, is_code))
    return result


def split_large_block(text: str, max_len: int, overlap: int) -> List[str]:
    """Dzieli zbyt długi fragment z zachowaniem całych bloków kodu lub bezpiecznym domknięciem ```."""
    segments = tokenize_markdown_preserving_code(text)
    chunks: List[str] = []
    buf = ""

    def flush_buf():
        nonlocal buf
        if buf.strip():
            chunks.append(buf.strip())
        buf = ""

    for seg_text, is_code in segments:
        if len(buf) + len(seg_text) <= max_len:
            buf += seg_text
            continue

        if is_code:
            flush_buf()
            if len(seg_text) <= max_len:
                buf = seg_text
            else:
                # Pojedynczy gigantyczny blok kodu > max_len: tniemy po liniach z domknięciem ```
                lines = seg_text.strip().splitlines()
                opening_fence = lines[0] if lines else "```"
                closing_fence = lines[-1] if len(lines) > 1 and lines[-1].strip().startswith("```") else "```"
                body_lines = lines[1:-1] if len(lines) >= 2 else lines
                code_buf: List[str] = []
                cur_len = len(opening_fence) + len(closing_fence) + 4
                for ln in body_lines:
                    if cur_len + len(ln) + 1 > max_len and code_buf:
                        chunks.append(f"{opening_fence}\n" + "\n".join(code_buf) + f"\n{closing_fence}")
                        code_buf = [ln]
                        cur_len = len(opening_fence) + len(closing_fence) + len(ln) + 5
                    else:
                        code_buf.append(ln)
                        cur_len += len(ln) + 1
                if code_buf:
                    chunks.append(f"{opening_fence}\n" + "\n".join(code_buf) + f"\n{closing_fence}")
        else:
            # Zwykły tekst (akapity / listy)
            paragraphs = re.split(r"(\n\n+)", seg_text)
            for para in paragraphs:
                if len(buf) + len(para) <= max_len:
                    buf += para
                else:
                    if buf.strip():
                        prev_tail = ""
                        if overlap > 0 and not buf.strip().endswith("```"):
                            prev_tail = buf.strip()[-overlap:]
                            # Wyrównaj do spacji/nowej linii
                            nl_idx = prev_tail.find(" ")
                            if nl_idx != -1:
                                prev_tail = prev_tail[nl_idx + 1:]
                        chunks.append(buf.strip())
                        buf = (prev_tail + "\n\n" + para.lstrip()) if prev_tail else para
                    else:
                        # Bardzo długi pojedynczy akapit
                        for i in range(0, len(para), max(200, max_len - overlap)):
                            piece = para[i:i + max_len].strip()
                            if piece:
                                chunks.append(piece)
                        buf = ""

    flush_buf()
    return chunks


def build_rag_chunks(md_text: str, max_len: int = 1600, overlap: int = 150) -> List[dict]:
    """Dzieli pełny Markdown semantycznie po nagłówkach (#, ##, ###) z metadanymi i ochroną kodu."""
    if not md_text.strip():
        return []

    # Najpierw maskujemy nagłówki wewnątrz bloków kodu ``` ... ```, np. komentarze Pythona `# komentarz`
    segments = tokenize_markdown_preserving_code(md_text)

    # Składamy sekcje po prawdziwych nagłówkach Markdown poza blokami kodu
    sections: List[Tuple[Dict[str, str], str]] = []
    current_meta = {"source": "", "h1": "", "h2": "", "h3": ""}
    current_lines: List[str] = []

    def push_section():
        cleaned = [ln for ln in current_lines if ln.strip() != "---"]
        content = "\n".join(cleaned).strip()
        if not content:
            return
        # Pomiń puste nagłówki bez żadnej treści (np. samo "# SOURCE: ..." przed właściwym "# Tytuł")
        non_header_lines = [ln for ln in cleaned if ln.strip() and not re.match(r"^#{1,3}\s+", ln.strip())]
        if non_header_lines:
            sections.append((dict(current_meta), content))

    for seg_text, is_code in segments:
        if is_code:
            current_lines.append(seg_text)
            continue

        for line in seg_text.splitlines():
            src_match = re.match(r"^#\s+(?:SOURCE|PDF|DOCX|FILE|CODE|REPOSITORY STRUCTURE):\s*(.+)$", line.strip())
            h1_match = re.match(r"^#\s+(.+)$", line)
            h2_match = re.match(r"^##\s+(.+)$", line)
            h3_match = re.match(r"^###\s+(.+)$", line)

            if src_match:
                push_section()
                current_lines = [line]
                current_meta = {
                    "source": src_match.group(1).strip(),
                    "h1": "",
                    "h2": "",
                    "h3": "",
                }
            elif h1_match:
                push_section()
                current_lines = [line]
                current_meta["h1"] = h1_match.group(1).strip()
                current_meta["h2"] = ""
                current_meta["h3"] = ""
            elif h2_match:
                push_section()
                current_lines = [line]
                current_meta["h2"] = h2_match.group(1).strip()
                current_meta["h3"] = ""
            elif h3_match:
                push_section()
                current_lines = [line]
                current_meta["h3"] = h3_match.group(1).strip()
            else:
                current_lines.append(line)

    push_section()

    # Łączymy bardzo krótkie sąsiednie sekcje z tego samego źródła lub dzielimy za długie
    final_chunks: List[dict] = []
    for meta, sec_text in sections:
        pieces = split_large_block(sec_text, max_len=max_len, overlap=overlap)
        for piece in pieces:
            clean_meta = {k: v for k, v in meta.items() if v}
            final_chunks.append({
                "id": len(final_chunks) + 1,
                "metadata": clean_meta,
                "chars": len(piece),
                "approx_tokens": max(1, round(len(piece) / 4)),
                "content": piece,
            })

    return final_chunks


def compile_state() -> Tuple[str, List[dict]]:
    """Scala wszystkie aktywne źródła z STATE i buduje chunki RAG."""
    enabled_sources = [s for s in STATE["sources"] if s.get("enabled", True)]
    if not enabled_sources:
        return "", []

    header = [
        f"# KNOWLEDGE BASE: {STATE['project_name']}",
        f"> Wygenerowano w DocForge Studio: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | Źródła: {len(enabled_sources)}",
        "",
    ]
    body = "\n\n".join(s["content"].strip() for s in enabled_sources if s["content"].strip())
    full_md = "\n".join(header) + "\n" + body
    chunks = build_rag_chunks(
        body,
        max_len=int(STATE.get("chunk_size", 1600)),
        overlap=int(STATE.get("chunk_overlap", 150)),
    )
    return full_md, chunks


def build_summary_payload() -> dict:
    full_md, chunks = compile_state()
    total_chars = len(full_md)
    return {
        "status": "ok",
        "project_name": STATE["project_name"],
        "chunk_size": STATE["chunk_size"],
        "chunk_overlap": STATE["chunk_overlap"],
        "sources": [
            {
                "id": s["id"],
                "type": s["type"],
                "title": s["title"],
                "origin": s["origin"],
                "chars": s["chars"],
                "approx_tokens": max(1, round(s["chars"] / 4)),
                "enabled": s.get("enabled", True),
                "created_at": s["created_at"],
            }
            for s in STATE["sources"]
        ],
        "chars": total_chars,
        "tokens": round(total_chars / 4),
        "chunks": len(chunks),
        "preview": full_md[:12000],
        "preview_truncated": total_chars > 12000,
    }


# =====================================================================
# ODKRYWANIE URL-I (SITEMAP XML + REKURENCJA + CRAWLER LINKÓW + LLMS.TXT)
# =====================================================================
DEFAULT_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,text/markdown,text/plain;q=0.8,*/*;q=0.7",
}


def normalize_doc_url(url: str) -> str:
    parsed = urlparse(url.strip())
    # Usuwamy fragment #anchor oraz zbędne parametry śledzące
    clean_path = parsed.path
    if clean_path != "/" and clean_path.endswith("/"):
        clean_path = clean_path.rstrip("/")
    return urlunparse((parsed.scheme, parsed.netloc, clean_path, "", "", ""))


def is_asset_url(url: str) -> bool:
    lower = urlparse(url).path.lower()
    bad_ext = (
        ".png", ".jpg", ".jpeg", ".gif", ".webp", ".svg", ".ico",
        ".css", ".js", ".woff", ".woff2", ".ttf", ".eot", ".mp4",
        ".mp3", ".zip", ".tar", ".gz", ".exe", ".dmg", ".pdf"
    )
    return lower.endswith(bad_ext)


async def parse_sitemap_recursive(client: httpx.AsyncClient, sitemap_url: str, depth: int = 0) -> List[str]:
    if depth > 2:
        return []
    try:
        resp = await client.get(sitemap_url, timeout=15.0)
        if resp.status_code != 200:
            return []
        text = resp.text
        if "<sitemapindex" in text.lower():
            sub_sitemaps = re.findall(r"<loc>\s*(https?://[^<\s]+)\s*</loc>", text)
            all_urls: List[str] = []
            for sub in sub_sitemaps[:15]:
                all_urls.extend(await parse_sitemap_recursive(client, sub, depth + 1))
            return all_urls
        return re.findall(r"<loc>\s*(https?://[^<\s]+)\s*</loc>", text)
    except Exception:
        return []


async def discover_doc_urls(
    client: httpx.AsyncClient,
    start_url: str,
    path_filter: str = "",
    max_pages: int = 50,
    mode: str = "auto",
) -> Tuple[List[str], str]:
    """
    Zwraca (lista_url, metoda_odkrycia).
    mode: 'auto' | 'single' | 'sitemap' | 'links'
    """
    start_url = start_url.strip()
    parsed = urlparse(start_url)
    base_origin = f"{parsed.scheme}://{parsed.netloc}"

    if mode == "single":
        return [start_url], "single"

    # Jeśli użytkownik podał bezpośrednio plik .xml / sitemap
    if start_url.lower().endswith(".xml") or "sitemap" in parsed.path.lower():
        raw_urls = await parse_sitemap_recursive(client, start_url)
        filtered = [
            normalize_doc_url(u)
            for u in raw_urls
            if (not path_filter or path_filter in u) and not is_asset_url(u)
        ]
        deduped = list(dict.fromkeys(filtered))
        return deduped[:max_pages], "sitemap_direct"

    # Jeśli użytkownik podał bezpośrednio llms.txt / llms-full.txt lub plik .md
    if parsed.path.lower().endswith((".txt", ".md")):
        return [start_url], "direct_text"

    # Automatyczny filtr ścieżki, jeśli użytkownik podał np. https://site.com/docs/indie/ i nie wpisał filtra
    effective_filter = path_filter.strip()
    if not effective_filter and parsed.path and parsed.path not in ("/", ""):
        # Bierzemy katalog nadrzędny lub samą ścieżkę sekcji
        p = parsed.path.rstrip("/")
        effective_filter = p

    # 1. Szukamy sitemap.xml na domenie i w podkatalogu
    if mode in ("auto", "sitemap"):
        candidate_sitemaps = [
            f"{base_origin}/sitemap.xml",
            f"{base_origin}/sitemap_index.xml",
        ]
        if parsed.path and parsed.path != "/":
            first_seg = "/" + parsed.path.strip("/").split("/")[0]
            candidate_sitemaps.insert(0, f"{base_origin}{first_seg}/sitemap.xml")

        for sm_url in dict.fromkeys(candidate_sitemaps):
            sm_urls = await parse_sitemap_recursive(client, sm_url)
            if sm_urls:
                matched = [
                    normalize_doc_url(u)
                    for u in sm_urls
                    if (not effective_filter or effective_filter in u) and not is_asset_url(u)
                ]
                deduped = list(dict.fromkeys(matched))
                if len(deduped) >= 2 or (len(deduped) == 1 and mode == "sitemap"):
                    # Upewnij się, że strona startowa jest pierwsza na liście
                    norm_start = normalize_doc_url(start_url)
                    if norm_start in deduped:
                        deduped.remove(norm_start)
                        deduped.insert(0, norm_start)
                    return deduped[:max_pages], f"sitemap ({sm_url})"

    if mode == "sitemap":
        return [start_url], "fallback_single"

    # 2. Fallback: Crawler linków wewnętrznych (BFS po nawigacji i treści dokumentacji)
    visited = set()
    discovered: List[str] = []
    queue = deque([normalize_doc_url(start_url)])

    # Do odkrywania linków odwiedzamy maksymalnie min(max_pages, 60) stron lub do zapełnienia kolejki
    while queue and len(discovered) < max_pages:
        curr = queue.popleft()
        if curr in visited:
            continue
        visited.add(curr)
        discovered.append(curr)

        # Jeśli mamy już wystarczająco dużo linków w kolejce + odkrytych, nie musimy skanować dalej na tym etapie
        if len(discovered) + len(queue) >= max_pages * 2 and len(discovered) >= 5:
            while queue and len(discovered) < max_pages:
                nxt = queue.popleft()
                if nxt not in visited:
                    visited.add(nxt)
                    discovered.append(nxt)
            break

        try:
            resp = await client.get(curr, timeout=12.0)
            if resp.status_code != 200 or "text/html" not in resp.headers.get("content-type", ""):
                continue
            soup = BeautifulSoup(resp.text, "lxml")
            for a in soup.find_all("a", href=True):
                href = urljoin(curr, a["href"].strip())
                p_href = urlparse(href)
                if p_href.netloc != parsed.netloc:
                    continue
                norm = normalize_doc_url(href)
                if is_asset_url(norm):
                    continue
                if effective_filter and effective_filter not in norm:
                    continue
                if norm not in visited and norm not in queue:
                    queue.append(norm)
        except Exception:
            continue

    return discovered[:max_pages], "link_crawler"


async def fetch_single_doc_page(client: httpx.AsyncClient, url: str) -> Tuple[bool, str, str]:
    """
    Pobiera pojedynczą stronę dokumentacji.
    Najpierw sprawdza surowy .md (Mintlify / GitBook / Nextra / llms.txt), potem czysty HTML -> Markdown.
    Zwraca (sukces, tytuł, markdown_block).
    """
    parsed = urlparse(url)

    # Jeśli URL sam w sobie jest plikiem .md lub .txt (np. llms-full.txt)
    if parsed.path.lower().endswith((".md", ".txt")):
        resp = await client.get(url, timeout=20.0)
        if resp.status_code == 200 and "<html" not in resp.text[:300].lower():
            txt = resp.text.strip()
            if txt:
                return True, Path(parsed.path).name, f"---\n# SOURCE: {url}\n\n{txt}"

    # 1. Próba pobrania natywnego .md (np. Mintlify / TakeProfit / Docusaurus llms)
    clean_target = url.rstrip("/")
    if parsed.path and parsed.path != "/":
        try:
            md_resp = await client.get(clean_target + ".md", timeout=8.0)
            ctype = md_resp.headers.get("content-type", "").lower()
            sample = md_resp.text[:300].lstrip().lower()
            if (
                md_resp.status_code == 200
                and len(md_resp.text.strip()) > 40
                and not sample.startswith("<!doctype")
                and not sample.startswith("<html")
                and ("markdown" in ctype or "text/plain" in ctype or sample.startswith("#") or sample.startswith("---"))
            ):
                return True, url, f"---\n# SOURCE: {url}\n\n{md_resp.text.strip()}"
        except Exception:
            pass

    # 2. Pobranie HTML i ekstrakcja czystego Markdowna
    resp = await client.get(url, timeout=18.0)
    if resp.status_code != 200:
        return False, url, ""

    title, md_body = html_to_clean_markdown(resp.text, url)
    if not md_body or len(md_body.strip()) < 20:
        return False, title, ""

    header_title = f" ({title})" if title and title != url else ""
    return True, title, f"---\n# SOURCE: {url}{header_title}\n\n{md_body}"


# =====================================================================
# PRZETWARZANIE PLIKÓW LOKALNYCH (PDF, DOCX, KOD, MARKDOWN)
# =====================================================================
def extract_pdf_to_markdown(raw_bytes: bytes, filename: str) -> str:
    reader = PdfReader(io.BytesIO(raw_bytes))
    pages_out = []
    for idx, page in enumerate(reader.pages, 1):
        try:
            txt = page.extract_text() or ""
        except Exception:
            txt = ""
        txt = re.sub(r"[ \t]+\n", "\n", txt)
        txt = re.sub(r"\n{3,}", "\n\n", txt).strip()
        if txt:
            pages_out.append(f"## Strona {idx}\n\n{txt}")
    body = "\n\n".join(pages_out)
    return f"---\n# PDF: {filename}\n\n{body}" if body else ""


def extract_docx_to_markdown(raw_bytes: bytes, filename: str) -> str:
    doc = DocxDocument(io.BytesIO(raw_bytes))
    lines = [f"---\n# DOCX: {filename}\n"]

    # Iterujemy po elementach dokumentu w kolejności występowania (akapity i tabele)
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    for child in doc.element.body.iterchildren():
        if isinstance(child, CT_P):
            p = Paragraph(child, doc)
            txt = p.text.strip()
            if not txt:
                continue
            style_name = (p.style.name if p.style else "").lower()
            if "heading 1" in style_name or "nagłówek 1" in style_name:
                lines.append(f"\n# {txt}\n")
            elif "heading 2" in style_name or "nagłówek 2" in style_name:
                lines.append(f"\n## {txt}\n")
            elif "heading 3" in style_name or "nagłówek 3" in style_name:
                lines.append(f"\n### {txt}\n")
            elif "list" in style_name:
                lines.append(f"- {txt}")
            elif "code" in style_name:
                lines.append(f"\n```\n{txt}\n```\n")
            else:
                lines.append(f"\n{txt}")
        elif isinstance(child, CT_Tbl):
            tbl = Table(child, doc)
            rows_data = []
            for row in tbl.rows:
                cells = [c.text.strip().replace("\n", " ") for c in row.cells]
                rows_data.append(cells)
            if rows_data:
                col_count = max(len(r) for r in rows_data)
                norm_rows = [r + [""] * (col_count - len(r)) for r in rows_data]
                lines.append("\n| " + " | ".join(norm_rows[0]) + " |")
                lines.append("| " + " | ".join(["---"] * col_count) + " |")
                for r in norm_rows[1:]:
                    lines.append("| " + " | ".join(r) + " |")
                lines.append("")

    return "\n".join(lines).strip()


def format_code_or_text_file(raw_bytes: bytes, display_name: str) -> str:
    ext = Path(display_name).suffix.lower()
    text_content = raw_bytes.decode("utf-8", errors="ignore").strip()
    if not text_content:
        return ""
    if ext in DOC_TEXT_EXTENSIONS:
        return f"---\n# FILE: {display_name}\n\n{text_content}"
    lang = CODE_EXTENSIONS.get(ext, ext.lstrip(".") or "text")
    fence = "````" if "```" in text_content else "```"
    return f"---\n# CODE: {display_name}\n\n{fence}{lang}\n{text_content}\n{fence}"


def add_source_entry(source_type: str, title: str, origin: str, content: str, replace_existing: bool = False):
    if replace_existing:
        STATE["sources"].clear()
    content = content.strip()
    if not content:
        return
    STATE["sources"].append({
        "id": uuid.uuid4().hex[:10],
        "type": source_type,
        "title": title,
        "origin": origin,
        "chars": len(content),
        "content": content,
        "enabled": True,
        "created_at": datetime.now().strftime("%H:%M:%S"),
    })


# =====================================================================
# ENDPOINTY API
# =====================================================================
@app.get("/", response_class=HTMLResponse)
async def serve_ui():
    html_path = BASE_DIR / "index.html"
    return html_path.read_text(encoding="utf-8")


@app.get("/api/state")
async def get_state():
    return build_summary_payload()


class SettingsUpdate(BaseModel):
    project_name: Optional[str] = None
    chunk_size: Optional[int] = None
    chunk_overlap: Optional[int] = None


@app.post("/api/settings")
async def update_settings(payload: SettingsUpdate):
    if payload.project_name is not None:
        clean_name = re.sub(r"[^\w\-]+", "_", payload.project_name.strip(), flags=re.UNICODE).strip("_")
        STATE["project_name"] = clean_name or "manual_ai"
    if payload.chunk_size is not None:
        STATE["chunk_size"] = max(300, min(20000, payload.chunk_size))
    if payload.chunk_overlap is not None:
        STATE["chunk_overlap"] = max(0, min(STATE["chunk_size"] // 2, payload.chunk_overlap))
    return build_summary_payload()


@app.post("/api/discover")
async def api_discover(
    url: str = Form(...),
    path_filter: str = Form(""),
    max_pages: int = Form(50),
    mode: str = Form("auto"),
):
    url = url.strip()
    # Oczyszczanie z ewentualnego wklejenia linku w formacie markdown [url](url)
    md_link = re.match(r"^\[.*?\]\((https?://[^)]+)\)$", url)
    if md_link:
        url = md_link.group(1)

    if not url.startswith(("http://", "https://")):
        url = "https://" + url

    try:
        async with httpx.AsyncClient(headers=DEFAULT_HEADERS, follow_redirects=True, verify=False) as client:
            # Sprawdzamy też czy witryna ma gotowy plik llms-full.txt / llms.txt
            parsed = urlparse(url)
            origin = f"{parsed.scheme}://{parsed.netloc}"
            llms_files = []
            for candidate in (f"{origin}/llms-full.txt", f"{origin}/llms.txt"):
                try:
                    r = await client.head(candidate, timeout=4.0)
                    if r.status_code == 200 and "text/html" not in r.headers.get("content-type", "").lower():
                        llms_files.append(candidate)
                except Exception:
                    pass

            urls, method = await discover_doc_urls(client, url, path_filter=path_filter, max_pages=max_pages, mode=mode)
            return {
                "status": "ok",
                "method": method,
                "count": len(urls),
                "urls": urls,
                "llms_files": llms_files,
            }
    except Exception as e:
        return JSONResponse(status_code=400, content={"status": "error", "message": str(e)})


async def run_crawl_background(
    job_id: str,
    url: str,
    path_filter: str,
    max_pages: int,
    mode: str,
    concurrency: int,
    replace_existing: bool,
    explicit_urls: Optional[List[str]] = None,
):
    job = JOBS[job_id]
    try:
        async with httpx.AsyncClient(headers=DEFAULT_HEADERS, follow_redirects=True, verify=False) as client:
            if explicit_urls:
                urls_to_fetch = explicit_urls[:max_pages]
                method = "selected_urls"
            else:
                job["phase"] = "Odkrywanie podstron dokumentacji..."
                urls_to_fetch, method = await discover_doc_urls(
                    client, url, path_filter=path_filter, max_pages=max_pages, mode=mode
                )

            job["method"] = method
            job["total"] = len(urls_to_fetch)

            if not urls_to_fetch:
                job["status"] = "error"
                job["message"] = "Nie znaleziono żadnych podstron pasujących do podanego adresu i filtra."
                return

            job["phase"] = f"Pobieranie i czyszczenie ({method})..."
            semaphore = asyncio.Semaphore(max(1, min(12, concurrency)))
            results_ordered: List[Optional[str]] = [None] * len(urls_to_fetch)

            async def worker(idx: int, target_url: str):
                if job.get("cancelled"):
                    return
                async with semaphore:
                    if job.get("cancelled"):
                        return
                    job["current_url"] = target_url
                    try:
                        ok, _, md_block = await fetch_single_doc_page(client, target_url)
                        if ok and md_block:
                            results_ordered[idx] = md_block
                            job["succeeded"] += 1
                        else:
                            job["failed"] += 1
                    except Exception:
                        job["failed"] += 1
                    finally:
                        job["completed"] += 1

            await asyncio.gather(*(worker(i, u) for i, u in enumerate(urls_to_fetch)))

            valid_blocks = [b for b in results_ordered if b]
            if not valid_blocks:
                job["status"] = "error"
                job["message"] = "Pobrano strony, ale nie udało się wyodrębnić treści tekstowej (strona może blokować ruch lub wymagać logowania)."
                return

            combined_md = "\n\n".join(valid_blocks)
            parsed_u = urlparse(url)
            domain_label = parsed_u.netloc + (path_filter or parsed_u.path[:30])
            add_source_entry(
                source_type="WEB",
                title=f"WWW: {domain_label} ({len(valid_blocks)} str.)",
                origin=url,
                content=combined_md,
                replace_existing=replace_existing,
            )

            # Jeśli nazwa projektu jest domyślna, ustaw ładną nazwę z domeny
            if STATE["project_name"] == "manual_ai":
                slug = re.sub(r"[^\w]+", "_", parsed_u.netloc.replace("www.", "")).strip("_")
                if path_filter:
                    slug += "_" + re.sub(r"[^\w]+", "_", path_filter).strip("_")
                STATE["project_name"] = slug[:50] or "manual_ai"

            job["status"] = "cancelled" if job.get("cancelled") else "done"
            job["phase"] = "Zakończono!"
    except Exception as e:
        job["status"] = "error"
        job["message"] = str(e)


@app.post("/api/crawl/start")
async def start_crawl(
    url: str = Form(...),
    path_filter: str = Form(""),
    max_pages: int = Form(50),
    mode: str = Form("auto"),
    concurrency: int = Form(6),
    replace_existing: bool = Form(False),
    selected_urls_json: str = Form(""),
):
    url = url.strip()
    md_link = re.match(r"^\[.*?\]\((https?://[^)]+)\)$", url)
    if md_link:
        url = md_link.group(1)
    if not url.startswith(("http://", "https://")):
        url = "https://" + url

    explicit_urls = None
    if selected_urls_json.strip():
        try:
            explicit_urls = json.loads(selected_urls_json)
        except Exception:
            explicit_urls = None

    job_id = uuid.uuid4().hex[:12]
    JOBS[job_id] = {
        "id": job_id,
        "status": "running",
        "phase": "Inicjalizacja...",
        "method": "",
        "total": len(explicit_urls) if explicit_urls else 0,
        "completed": 0,
        "succeeded": 0,
        "failed": 0,
        "current_url": url,
        "cancelled": False,
        "message": "",
        "started_at": time.time(),
    }

    asyncio.create_task(
        run_crawl_background(
            job_id=job_id,
            url=url,
            path_filter=path_filter.strip(),
            max_pages=max(1, min(1000, max_pages)),
            mode=mode,
            concurrency=concurrency,
            replace_existing=replace_existing,
            explicit_urls=explicit_urls,
        )
    )
    return {"status": "ok", "job_id": job_id}


@app.get("/api/crawl/status/{job_id}")
async def crawl_status(job_id: str):
    job = JOBS.get(job_id)
    if not job:
        raise HTTPException(status_code=404, detail="Nie znaleziono zadania.")
    resp = dict(job)
    if job["status"] in ("done", "cancelled"):
        resp["summary"] = build_summary_payload()
    return resp


@app.post("/api/crawl/stop/{job_id}")
async def stop_crawl(job_id: str):
    job = JOBS.get(job_id)
    if job and job["status"] == "running":
        job["cancelled"] = True
    return {"status": "ok"}


@app.post("/api/upload")
async def upload_files(
    files: List[UploadFile] = File(...),
    replace_existing: bool = Form(False),
):
    if replace_existing:
        STATE["sources"].clear()

    processed_files = 0
    code_bundle: List[str] = []
    code_count = 0

    for f in files:
        raw = await f.read()
        if not raw:
            continue
        fname = f.filename or "plik"
        # Pomijamy pliki z ignorowanych katalogów przy wrzucaniu całych folderów z przeglądarki
        parts = set(Path(fname).parts)
        if parts & IGNORED_DIRS:
            continue

        ext = Path(fname).suffix.lower()
        try:
            if ext == ".pdf":
                md_doc = extract_pdf_to_markdown(raw, fname)
                if md_doc:
                    add_source_entry("PDF", f"PDF: {Path(fname).name}", fname, md_doc)
                    processed_files += 1
            elif ext == ".docx":
                md_doc = extract_docx_to_markdown(raw, fname)
                if md_doc:
                    add_source_entry("DOCX", f"DOCX: {Path(fname).name}", fname, md_doc)
                    processed_files += 1
            elif ext in CODE_EXTENSIONS or ext in DOC_TEXT_EXTENSIONS:
                formatted = format_code_or_text_file(raw, fname)
                if formatted:
                    if len(files) > 5:
                        code_bundle.append(formatted)
                        code_count += 1
                    else:
                        label_type = "DOC" if ext in DOC_TEXT_EXTENSIONS else "CODE"
                        add_source_entry(label_type, f"{label_type}: {fname}", fname, formatted)
                    processed_files += 1
        except Exception:
            continue

    if code_bundle:
        add_source_entry(
            "CODE",
            f"Paczka plików / kodu ({code_count} plików)",
            "upload_batch",
            "\n\n".join(code_bundle),
        )

    payload = build_summary_payload()
    payload["processed_files"] = processed_files
    return payload


@app.post("/api/scan_folder")
async def scan_local_folder(
    folder_path: str = Form(...),
    replace_existing: bool = Form(False),
):
    root = Path(folder_path.strip().strip('"').strip("'"))
    if not root.exists() or not root.is_dir():
        return JSONResponse(
            status_code=400,
            content={"status": "error", "message": f"Podana ścieżka nie istnieje lub nie jest folderem: {root}"}
        )

    if replace_existing:
        STATE["sources"].clear()

    collected_blocks: List[str] = []
    file_count = 0

    # Budujemy drzewo struktury plików na początku paczki (jak Repomix)
    tree_lines = [f"---\n# REPOSITORY STRUCTURE: {root.name}\n\n```text"]
    matched_files: List[Path] = []

    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in sorted(dirnames) if d not in IGNORED_DIRS and not d.startswith(".")]
        for fn in sorted(filenames):
            fp = Path(dirpath) / fn
            ext = fp.suffix.lower()
            if ext in CODE_EXTENSIONS or ext in DOC_TEXT_EXTENSIONS or ext in (".pdf", ".docx"):
                matched_files.append(fp)
                rel = fp.relative_to(root).as_posix()
                tree_lines.append(f"  {rel}")

    tree_lines.append("```")

    for fp in matched_files:
        try:
            if fp.stat().st_size > 15 * 1024 * 1024:  # limit 15 MB na pojedynczy plik
                continue
            raw = fp.read_bytes()
            rel_name = fp.relative_to(root).as_posix()
            ext = fp.suffix.lower()
            if ext == ".pdf":
                md = extract_pdf_to_markdown(raw, rel_name)
            elif ext == ".docx":
                md = extract_docx_to_markdown(raw, rel_name)
            else:
                md = format_code_or_text_file(raw, rel_name)
            if md:
                collected_blocks.append(md)
                file_count += 1
        except Exception:
            continue

    if not collected_blocks:
        return JSONResponse(
            status_code=400,
            content={"status": "error", "message": "Nie znaleziono obsługiwanych plików kodu lub dokumentów w tym folderze."}
        )

    full_repo_md = "\n".join(tree_lines) + "\n\n" + "\n\n".join(collected_blocks)
    add_source_entry(
        "REPO",
        f"Folder: {root.name} ({file_count} plików)",
        str(root),
        full_repo_md,
    )
    if STATE["project_name"] == "manual_ai":
        STATE["project_name"] = re.sub(r"[^\w\-]+", "_", root.name).strip("_") or "manual_ai"

    return build_summary_payload()


@app.delete("/api/sources/{source_id}")
async def delete_source(source_id: str):
    if source_id == "all":
        STATE["sources"].clear()
    else:
        STATE["sources"] = [s for s in STATE["sources"] if s["id"] != source_id]
    return build_summary_payload()


@app.post("/api/sources/{source_id}/toggle")
async def toggle_source(source_id: str):
    for s in STATE["sources"]:
        if s["id"] == source_id:
            s["enabled"] = not s.get("enabled", True)
            break
    return build_summary_payload()


@app.get("/api/full_markdown")
async def get_full_markdown():
    full_md, _ = compile_state()
    return {"status": "ok", "markdown": full_md, "chars": len(full_md)}


@app.post("/api/save_disk")
async def save_to_disk():
    full_md, chunks = compile_state()
    if not full_md.strip():
        return JSONResponse(status_code=400, content={"status": "error", "message": "Brak danych do zapisania."})

    prefix = STATE["project_name"] or "manual_ai"
    md_path = OUTPUT_DIR / f"{prefix}.md"
    json_path = OUTPUT_DIR / f"{prefix}_rag_chunks.json"

    md_path.write_text(full_md, encoding="utf-8")
    json_path.write_text(json.dumps(chunks, ensure_ascii=False, indent=2), encoding="utf-8")

    return {
        "status": "ok",
        "output_dir": str(OUTPUT_DIR),
        "md_file": str(md_path),
        "json_file": str(json_path),
        "chunks": len(chunks),
    }


@app.get("/api/export/{fmt}")
async def export_data(fmt: str):
    full_md, chunks = compile_state()
    prefix = STATE["project_name"] or "manual_ai"

    if fmt == "md":
        return Response(
            content=full_md.encode("utf-8"),
            media_type="text/markdown; charset=utf-8",
            headers={"Content-Disposition": f'attachment; filename="{prefix}.md"'},
        )
    elif fmt == "json":
        return Response(
            content=json.dumps(chunks, ensure_ascii=False, indent=2).encode("utf-8"),
            media_type="application/json; charset=utf-8",
            headers={"Content-Disposition": f'attachment; filename="{prefix}_rag.json"'},
        )
    elif fmt == "jsonl":
        lines = "\n".join(json.dumps(c, ensure_ascii=False) for c in chunks)
        return Response(
            content=lines.encode("utf-8"),
            media_type="application/x-ndjson; charset=utf-8",
            headers={"Content-Disposition": f'attachment; filename="{prefix}_rag.jsonl"'},
        )
    elif fmt == "html_print":
        html_body = markdown2.markdown(
            full_md,
            extras=["fenced-code-blocks", "tables", "strike", "cuddled-lists", "code-friendly"],
        )
        printable = f"""<!DOCTYPE html>
<html lang="pl">
<head>
<meta charset="utf-8">
<title>{prefix} — Dokumentacja</title>
<style>
  body {{ font-family: 'Segoe UI', system-ui, -apple-system, sans-serif; line-height: 1.55; color: #111827; max-width: 920px; margin: 24px auto; padding: 0 24px; }}
  h1, h2, h3 {{ color: #0f172a; page-break-after: avoid; margin-top: 1.5em; }}
  h1 {{ font-size: 1.6rem; border-bottom: 2px solid #e2e8f0; padding-bottom: 6px; }}
  h2 {{ font-size: 1.25rem; border-bottom: 1px solid #e2e8f0; padding-bottom: 4px; }}
  pre {{ background: #f8fafc; border: 1px solid #cbd5e1; padding: 12px 14px; border-radius: 6px; overflow-x: auto; font-size: 12px; page-break-inside: avoid; white-space: pre-wrap; word-break: break-word; }}
  code {{ font-family: Consolas, 'Cascadia Code', monospace; font-size: 0.9em; background: #f1f5f9; padding: 1px 4px; border-radius: 4px; }}
  pre code {{ background: none; padding: 0; }}
  table {{ border-collapse: collapse; width: 100%; margin: 14px 0; font-size: 13px; page-break-inside: avoid; }}
  th, td {{ border: 1px solid #cbd5e1; padding: 6px 10px; text-align: left; }}
  th {{ background: #f1f5f9; font-weight: 600; }}
  hr {{ border: none; border-top: 2px solid #cbd5e1; margin: 28px 0; }}
  @media print {{
    .no-print {{ display: none; }}
    body {{ max-width: 100%; margin: 0; padding: 10px; }}
  }}
</style>
</head>
<body>
  <div class="no-print" style="background:#eff6ff;border:1px solid #93c5fd;padding:12px 16px;border-radius:8px;margin-bottom:20px;display:flex;justify-content:space-between;align-items:center;">
    <span>Podgląd wydruku PDF dla pliku <strong>{prefix}</strong></span>
    <button onclick="window.print()" style="background:#2563eb;color:#fff;border:none;padding:8px 16px;border-radius:6px;cursor:pointer;font-weight:600;">Drukuj / Zapisz jako PDF</button>
  </div>
  {html_body}
  <script>setTimeout(() => window.print(), 400);</script>
</body>
</html>"""
        return HTMLResponse(content=printable)
    raise HTTPException(status_code=400, detail="Nieznany format eksportu.")


if __name__ == "__main__":
    import uvicorn
    uvicorn.run("server:app", host="127.0.0.1", port=8000, reload=False)
