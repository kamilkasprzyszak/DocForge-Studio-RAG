# DocForge Studio — Ekstraktor Dokumentacji Technicznych pod Bazy Wiedzy AI & RAG

Lokalna aplikacja serwerowa (`Python`, `FastAPI`, `AsyncIO`, `HTTPX`) automatyzująca pobieranie dokumentacji ze stron WWW (`sitemap.xml`, `llms.txt`, Mintlify, Docusaurus, GitBook, ReadTheDocs), konwersję dokumentów biurowych (`.pdf`, `.docx`) oraz pakowanie lokalnych repozytoriów kodu do czystego formatu **Markdown (`.md`)** oraz semantycznie pociętych paczek **RAG (`.json` / `.jsonl`)**.

---

## Problem biznesowy, który rozwiązuje narzędzie
Wdrożenie firmowego asystenta AI opartego o dokumentację produktu, procedury wewnętrzne lub instrukcje techniczne rozbija się najczęściej o **brudne dane wejściowe**: szum nawigacyjny ze stron HTML oraz mechaniczne cięcie tekstu co stałą liczbę znaków, które rozrywa tabele i bloki kodu w połowie. `DocForge Studio` automatyzuje cały etap przygotowania czystego kontekstu (*Context Engineering*).

---

## Kluczowe funkcje techniczne (`server.py` + `index.html`)

1. **Auto-Discovery i asynchroniczny crawler dokumentacji WWW (`HTTPX` + `asyncio.Semaphore`):**
   * Automatycznie wykrywa pliki `llms-full.txt`, `llms.txt`, zagnieżdżone indeksy `sitemap.xml` lub uruchamia wewnętrzny crawler podstron w obrębie wskazanej ścieżki URL.
   * Pozwala podejrzeć i przefiltrować listę znalezionych adresów przed pobraniem oraz kontrolować współbieżność zapytań na żywo z możliwością bezpiecznego zatrzymania zadania.
2. **Ekstrakcja wieloźródłowa ("Koszyk Wiedzy"):**
   * Przeciągnij i upuść (`Drag & Drop`) pliki `.pdf` (`PyPDF`), `.docx` (`python-docx`) oraz pliki tekstowe.
   * Skaner lokalnych katalogów kodu budujący drzewo projektu z automatycznym pomijaniem katalogów roboczych (`node_modules`, `.git`, `.venv`, `dist`).
3. **Semantyczny Chunking pod bazy wektorowe RAG (z ochroną kodu):**
   * Dzieli dokumentację zgodnie z hierarchią nagłówków (`#`, `##`, `###`), zachowując ścieżkę metadanych sekcji w każdym fragmencie.
   * Chroni bloki kodu ```` ``` ```` przed przecięciem w połowie i nie myli komentarzy `#` wewnątrz skryptów Pythona/Basha z nagłówkami Markdown.
   * Konfigurowalne parametry `chunk_size` oraz `chunk_overlap`.
4. **Wielowariantowy eksport:**
   * Pojedynczy skonsolidowany plik `.md` lub kopiowanie całości jednym kliknięciem do schowka.
   * Gotowe paczki `.json` / `.jsonl` pod bazy wektorowe (`Qdrant`, `ChromaDB`, `FAISS`, `pgvector`).

---

## Jak uruchomić?

```powershell
python -m venv .venv
.\.venv\Scripts\pip install -r requirements.txt
.\.venv\Scripts\python -m uvicorn server:app --host 127.0.0.1 --port 8000
```
*(Na systemie Windows po utworzeniu środowiska `.venv` wystarczy dwukrotnie kliknąć plik `start.bat` — aplikacja otworzy interfejs w przeglądarce pod adresem `http://127.0.0.1:8000`).*

---

## Stack technologiczny
* **Backend:** Python 3.11+, FastAPI, Uvicorn, Pydantic, AsyncIO, HTTPX
* **Parsowanie i konwersja:** BeautifulSoup4 (`lxml`), Markdownify (z rozszerzonym konwerterem bloków `<pre><code>`), PyPDF, python-docx
* **Frontend:** HTML5, CSS3, Vanilla JavaScript (podgląd postępu zadań w czasie rzeczywistym, Drag & Drop)
