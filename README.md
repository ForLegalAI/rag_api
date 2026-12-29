# ID-based RAG FastAPI

> ## About this fork
>
> This is a fork of [danny-avila/rag_api](https://github.com/danny-avila/rag_api), tailored for legal-office document workflows. It keeps full upstream compatibility (same API, same LibreChat integration) while changing how several document types are loaded and adding new ones. **Key differences from upstream:**
>
> - **Remote OCR via Mistral** — PDFs and standalone images (`.png`, `.jpg`, `.jpeg`, `.gif`, `.bmp`, `.tif`/`.tiff`, `.webp`) are OCR'd through the [Mistral OCR API](https://docs.mistral.ai/) instead of a bundled local OCR engine. Set `MISTRAL_API_KEY` to enable. Because OCR is remote, the local OCR/computer-vision stack (`rapidocr-onnxruntime`, `opencv`, `onnxruntime`) has been **removed**, which also makes the image considerably smaller.
> - **Richer DOCX text extraction** — `.docx` files routed to `/text` are converted with [pandoc](https://pandoc.org/), preserving tracked changes, comments, and (optionally) headers/footers. Tables are written as compact pipe tables and the Markdown is cleaned of extraction noise, so a bilingual contract laid out as one long table no longer extracts at several times its content size. Configurable via `DOCX_TEXT_USE_PANDOC`, `DOCX_TEXT_TRACK_CHANGES`, `DOCX_TEXT_INCLUDE_HEADERS_FOOTERS`, `DOCX_TEXT_TABLE_STYLE`, `DOCX_TEXT_CLEANUP`, `DOCX_TEXT_STRIP_HEADING_ANCHORS` and `DOCX_TEXT_DROP_TOC`.
> - **Email support** — `.eml` and `.msg` (Outlook) files are parsed, with sender/recipient/subject/date headers optionally prepended (`EMAIL_INCLUDE_HEADERS`). Bcc is never exposed.
> - **`.rtf` support** added.
> - **Excel workbooks as tables** (`.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xls`): one Markdown table per sheet, values as Excel shows them, on `/text` and on the embedding routes. See [Excel workbooks](#excel-workbooks-xlsx-xls). Files embedded before keep their old chunks until they are embedded again.
> - **PowerPoint slides** (`.pptx`, `.pptm`, `.ppsx`, `.ppsm`, `.potx`, `.potm`): one part per slide, its number as the page, without placeholder prompts, on `/text` and on the embedding routes. Legacy `.ppt` is refused with a clear error. See [PowerPoint presentations](#powerpoint-presentations-pptx). Files embedded before keep their old text until embedded again.
> - **`.odt` support** (OpenDocument text): headings, lists, tables, notes, text boxes, tracked changes, comments and headers/footers, on `/text` and on the embedding routes. See [OpenDocument text](#opendocument-text-odt).
> - **JSON Lines** (`.jsonl`, `.ndjson`) load as text, and `.msg` is also recognized by the `application/x-msg` alias some Windows clients send.
> - **Legacy `.doc` is rejected** with a clear error asking the user to convert to `.docx` (the old binary format could not be loaded reliably).
> - **Czech data-box messages (`.zfo`)** are read: the envelope (sender, recipient, reference numbers, delivery and acceptance times) written in Czech, then each attached file read as if uploaded on its own. See [Data-box messages](#data-box-messages-zfo).
> - **`/text` can return pages** (`pages=true`), and an OCR outage is answered with **HTTP 503** instead of 400. See [Text extraction](#text-extraction-text).
> - **Text-only keys**: services that only need `/text` can each have their own key (`TEXT_JWT_SECRET_<SERVICE>`) instead of `JWT_SECRET`.
> - **Stored chunks number pages from 0** (`metadata.page`), as LibreChat's file search expects.
> - **ASiC containers (`.asice`, `.asics`, `.sce`, `.scs`) are refused for now** with a clear "not supported yet" error. They are ZIP archives, and reading one safely needs its own limits (entry count, compression ratio, never extracting under an entry's own name), which are not built yet.
>
> **Prebuilt image:** [`georgx22/rag_api_lite`](https://hub.docker.com/r/georgx22/rag_api_lite) on Docker Hub — the lite build (no local embedding stack; uses remote embeddings + remote Mistral OCR).

## Overview
This project integrates Langchain with FastAPI in an Asynchronous, Scalable manner, providing a framework for document indexing and retrieval, using PostgreSQL/pgvector.

Files are organized into embeddings by `file_id`. The primary use case is for integration with [LibreChat](https://librechat.ai), but this simple API can be used for any ID-based use case.

The main reason to use the ID approach is to work with embeddings on a file-level. This makes for targeted queries when combined with file metadata stored in a database, such as is done by LibreChat.

The API will evolve over time to employ different querying/re-ranking methods, embedding models, and vector stores.

## Features
- **Document Management**: Methods for adding, retrieving, and deleting documents.
- **Vector Store**: Utilizes Langchain's vector store for efficient document retrieval.
- **Asynchronous Support**: Offers async operations for enhanced performance.

## Text extraction (`/text`)

`POST /text` (multipart: `file_id`, `file`, optional `entity_id`) returns `{text, file_id, filename, known_type}`, unchanged for existing callers. Two additions are opt-in or appear only where they apply:

- **`pages=true`** (form field) adds `pages`: one `{"page": int | null, "file": str | null, "text": str}` entry per loaded part, in order. `page` is the 1-based page number where the format has pages (PDFs and images through OCR) and `null` otherwise (plain text, an e-mail body, a data-box envelope). `file` is the attached file's name for a part read out of a container (a `.zfo`'s attachments), `null` for anything else. With `pages=true` the response also carries `title` (`null` unless the loader knows one).
- **`title`** is also returned without `pages=true`, but only when a loader knows one: today only `.zfo`, as `YYYY-MM-DD <subject>` (`Doručenka: <subject>` for a delivery receipt).

**Errors.** A file that cannot be read (unsupported, damaged, encrypted) is answered with **400**, as before. A failure that is the service's, not the file's, is answered with **503**, on `/text` and on the embedding routes (`/embed`, `/embed-upload`, `/local/embed`): Mistral OCR answering 408, 425, 429 or 5xx after the SDK's retries, timing out, or being unreachable (also through the proxy). The detail names the cause (e.g. `File reading is temporarily unavailable: Mistral OCR answered HTTP 503. Please try again later.`); the same request can be retried later. A configuration fault stays a 400: a missing `MISTRAL_API_KEY`, a key Mistral refuses (401/403), a `MISTRAL_SERVER_URL` that answers 404/405 or something other than an OCR response (a captive portal), a proxy requiring authentication (407), redirect loops or URLs that cannot work, or missing pandoc.

**Size.** `TEXT_EXTRACTION_MAX_CHARS` limits the text `/text` returns for one file. A longer text is answered with **413**, and the detail names its size and the limit; it is never cut, because a contract that stops mid-clause looks complete. By default there is no limit. The size counts characters of `text`; with `pages=true` the response holds the text twice. The size of every extracted text is logged (`Text extracted | type=xlsx | parts=3 | chars=… | file_id='…'`), a refused one as a warning. The type is `code` for source code and `other` for an unknown extension, which may be a piece of the file's name. The embedding routes are not limited: they split the text and never return it whole. The limit is applied after reading, so OCR of a refused file has been paid for. LibreChat may not show the refusal: by default it then reads the file with its own parser, as after any other error of `/text`.

**Page numbers in stored chunks.** Loaders number pages from 1; chunks stored by the embedding routes carry `metadata.page` numbered from **0**, as LangChain's `PyPDFLoader` does and LibreChat's file search assumes (it shows `page + 1`). `/text` pages stay 1-based, and `GET /documents/{id}/context` shows stored pages from 1 again (`# PAGE 1` for stored page 0). Files embedded before this change keep their 1-based pages (shown one page too high in LibreChat) until they are embedded again.

## OpenDocument text (`.odt`)

An `.odt` is read from its XML and converted with **pandoc**. On `/text` it gives the same kind of Markdown as a `.docx`, and the `DOCX_TEXT_*` settings below apply to it too; the embedding routes get the final text without comments, with one line per table row. Pandoc's own `.odt` reader is not used, because it leaves out table header rows, nested tables, dates and other fields, text boxes, deleted text and comments.

- **Tracked changes** follow `DOCX_TEXT_TRACK_CHANGES`: `all` marks insertions and deletions with author and date and shows comments, `accept` gives the final text, `reject` the original.
- **List numbers** are those of the document, also where a list goes on after other text or starts at another number. A nested level shows its own number under its parent (`1.` under `7.`, not `7.1.`), or under a bullet when it goes on after other text; a number that cannot be determined becomes a bullet. With `all`, the numbers are those of the final text and a deleted item has none. An item whose whole text was deleted can still take a number.
- **Not read:** pictures and their descriptions, embedded objects (charts, formulas), link addresses, automatic heading numbers, and the mark of a paragraph break that was inserted or deleted without text. Text formatted as hidden is read like any other.
- **Errors:** a damaged or password-protected file, and one too large or too complex (over 16 MiB or 500,000 elements of XML, or over a minute or 1 GB in pandoc), are answered with a 400 that says so. At most two `.odt` files are read at once; others wait. `DOCX_TEXT_USE_PANDOC=False` has no effect on `.odt`, which has no other reader.
- `.ods`, `.odp` and `.ott` are not supported.

## Excel workbooks (`.xlsx`, `.xls`)

Each sheet is one Markdown table under `## <sheet name>`, so that every value stays under its own column. What a file is, is told by its content, not by its name. Macros are never run or read.

- **Layout:** a title above the table is plain text. Empty rows and columns are left out. A header is recognised by its texts, bold type and the values under it (up to three rows, joined as `2025 / CZK`); otherwise the columns are headed by their letters (`A`, `B`, …). A first row of only texts above numbers is taken for a header even if it is data. A label merged over several rows is repeated on each of them, a merged number is not.
- **Numbers** are shown as in Excel, without thousands separators: `21%`, `-1493.75 Kč`, `00012345`, `2026-01-15`, `30:15`. When Excel hides something, the exact value follows: `21% [0.2149]`, `1235 [1234567]`. Rounding below 0.01 %, and rounding money to two decimal places, is not marked. A currency is shown only when the file itself defines it.
- **Marked:** hidden sheets, rows and columns (their content is read), comments (`[comment Novák: …]`), formulas saved without a result (`[no saved result: C9 =SUM(C5:C8)]`; an `.xls` does not say this), workbooks calculated only on request, and charts and text boxes, which are not read (not told for `.xls`).
- **Embedding:** chunks hold whole rows, each with the sheet's name and, when one was recognised, the header (left out where it is unclear whether it still applies). A row longer than a chunk goes on in the next one in its own columns, with its first cell repeated. `metadata.sheet` names the sheet. `GET /documents/{id}/context` leaves the repeated lines out.
- **Errors:** a damaged or password-protected file, one over 2 million filled cells or otherwise too large, a web page or text file named `.xls`, and `.xlsb` and `.ods` are answered with a 400 that says so. At most two workbooks are read at once; others wait.

## PowerPoint presentations (`.pptx`)

Each slide is one part under `## Slide 7: <title>`. Its number is the page: `pages=true` returns it, and a citation in LibreChat points at the slide.

- **Read:** texts with their bullets, levels and list numbers, tables (Markdown; the text of a cell merged over rows, or over columns of the header, is repeated unless it has a digit, so that no amount counts twice; a year in the header is), the values of charts with the names of their axes, SmartArt as an outline, comments (`[comment Novák: …]`). Struck-through text is written `~~so~~`, a raised footnote mark `1000^1`, a formula in one line. Shapes are read from top to bottom, those side by side from left to right.
- **Speaker notes are included**, under `[speaker notes]`. They are often meant for the speaker only, and whoever can query the file can read them. Hidden slides are marked `(hidden slide)`, shapes that are hidden or beside the slide `[not visible on the slide]`.
- **Left out:** the prompts of placeholders nobody filled in ("Click to add title", also in Czech and Slovak), slide numbers, automatic dates, and what stands only on the layout or master. A footer or typed date is given once, on the first slide that has it.
- **Not read:** pictures, embedded objects, unusual formulas and what is drawn into a chart. The text says so (for a picture only over a quarter of the slide or alone on it). Alternative texts and the targets of links are left out.
- **Embedding:** a slide longer than a chunk is cut between lines, a longer line between words; each part starts with the slide's heading (a long title cut), and a table goes on with its header, a long row in its own columns. Empty slides are not stored.
- **Errors:** a damaged, password-protected or too large file, a legacy `.ppt` and an `.odp` are answered with a 400 that says so. At most two presentations are read at once; others wait.

## Data-box messages (`.zfo`)

A `.zfo` (or a file sent as `application/vnd.software602.filler.form-xml-zip`) exported from a Czech data box (ISDS) is read as:

1. **The envelope**, in Czech: `# Datová zpráva: <subject>` (`# Doručenka: …` for a delivery receipt), then subject, sender and recipient with their data-box IDs, to whose hands, both sides' reference numbers (Č. j., Sp. zn.), when the message was delivered to the box and when it was accepted (`Doručeno: 14. 3. 2026 10:02 (2026-03-14), fikcí` / `, přihlášením`, in Prague time), status, personal delivery, legal authorization, message ID, the list of attachments (each noted if it was not read, and why), and for a receipt its events.
2. **Each attached file**, main document first, read by the loader a standalone upload of it would get (PDFs and scans through Mistral OCR, `.docx` through pandoc on `/text`, `.odt`, …). The first part of each starts with `## Příloha N: <name>`; pages keep the attachment's own page numbers.

Each part's metadata has `source` (the `.zfo`'s file name), `part` (`envelope` or `attachment`) and, for attachments, `attachment` (the file's name) and `page`. On the embedding routes every chunk of an attachment starts with one line giving its message (left out again in the full text from `GET /documents/{id}/context`), e.g. `[Datová zpráva: Rozsudek · Krajský soud v Praze · doručeno 14. 3. 2026 · příloha rozsudek.pdf, s. 2]`, because LibreChat's file search shows the model only the `.zfo`'s file name and the chunk text. `/text` never carries that line.

- **Attachments that cannot be read** (unsupported format, legacy `.doc`, an encrypted or damaged file, binary data of an unknown type, empty) are listed in the envelope as not read, with the reason, and reading continues. A message inside the message is listed but not opened. An OCR outage or a configuration fault (no OCR key or one Mistral refuses, no pandoc) fails the whole request (503 or 400), since no attachment could be read correctly until it is fixed.
- **Limits:** `CONTAINER_MAX_ATTACHMENTS` (default `100`) attached files read per message, and `CONTAINER_MAX_TOTAL_BYTES` (default `104857600`, 100 MiB) of decoded attachments in all. Attachments past the count are summed up in one line of the envelope and never decoded (the main document is always among those kept); attachments past the byte limit are listed by name as not read and are not decoded either. `0` disables a limit.
- **Safety:** attached files are written to a private temporary directory under random names (never a name taken from the message) and removed once read. The CMS structure is walked without a library, only as far as the signed content (DER or BER), each element once, nesting limited. The XML must be UTF-8, as ISDS writes it (other encodings are refused), and XML with a DOCTYPE is refused, so no entity is expanded or fetched. Reasons for files not read name the file, never a temporary path or name, and an OCR service's error is given as its HTTP status only; the context line for chunks is kept short whatever the envelope holds, and says `dodáno` (delivered to the box) instead of `doručeno` when the message has no acceptance time.
- **The signature is not verified.** The file is trusted as any upload is; verifying it would need the ISDS certificate chain and timestamp.

## Retrieval scope

Chunks are owned. Every route that reads or removes stored content resolves the
caller's owner set from the verified token and puts it into the store query
*before* ranking, so a chunk outside that set is never read into the process.
The owner set is built in one place — `app/scope.py` — rather than re-derived per
route.

Before this release these routes addressed the store by caller-supplied
`file_id` alone, or authorized a whole result set from the first hit returned:

- `GET /ids` listed every file id in the deployment.
- `POST /query_multiple` performed no authorization at all, so pairing it with
  `GET /ids` disclosed the content of every file to any authenticated caller.
- `POST /query` authorized the whole result set from `documents[0]`, so any hit
  behind the first was never checked. A `file_id` is chosen by whoever uploads,
  so an attacker's own row ranking first authorized the rows behind it.
- `GET /documents`, `GET /documents/{id}/context` and `DELETE /documents` read or
  deleted the chunks of any file id the caller could name.
- A chunk with no recorded `user_id` read as "belongs to everyone".
- On the synchronous store path, a failed ingestion rolled back by `file_id`
  alone, so an upload under someone else's file id destroyed their chunks. The
  async pgvector pipeline already scopes its rollback to the ingestion attempt.

**What changes for callers.** A caller reads and deletes only what it owns. A
file id outside the caller's scope answers "not found" rather than "found but
refused", so none of these routes is an existence oracle. Chunks with no
`user_id` are owned by nobody and are no longer readable — if a deployment holds
such rows and still needs them, stamp an owner on them before upgrading:

```sql
UPDATE langchain_pg_embedding
SET cmetadata = jsonb_set(cmetadata, '{user_id}', '"<owner>"')
WHERE cmetadata->>'user_id' IS NULL;
```

**If this deployment ever ran without `JWT_SECRET`, check for `public` too.** With
no signing key configured there is no caller identity to record, so every chunk
written in that period is owned by the literal string `public`. Once a signing
key is set, callers arrive with their own ids and none of them owns `public`, so
that content stops being readable. Routes other than `/query` returned it to
everybody before this release, which is exactly the hole being closed — but if
the content is still wanted, give it a real owner first:

```sql
-- inspect before rewriting: this is content nobody was ever identified as owning
SELECT count(*) FROM langchain_pg_embedding WHERE cmetadata->>'user_id' = 'public';
```

Deployments that never set `JWT_SECRET` are unaffected: with no key configured
the read scope is `public` as well, so what was written is what is read.

`atlas-mongo` deployments must add `user_id` to the vector search index first;
see [Use Atlas MongoDB as Vector Database](#use-atlas-mongodb-as-vector-database).

**Deleting entity-owned files requires `entity_id`.** Chunks embedded under an
`entity_id` — an agent knowledge base, for instance — are owned by that entity
rather than by the uploading user, so `DELETE /documents` needs the same
`entity_id` that the upload used, as a query parameter alongside the JSON body of
file ids. A delete that omits it resolves to the caller's own scope, matches
nothing, and answers 404 with the chunks left in place. Because a 404 is
indistinguishable from "already deleted", a caller that treats it as success will
orphan those chunks silently.

**Upgrade the client first.** Deploy order matters, in one direction only:

- A client that sends `entity_id` against an *older* build is inert — the
  parameter is simply undeclared there, so the request behaves exactly as before.
- An *older* client against this build orphans every agent knowledge-base file it
  tries to delete.

So upgrade the client first, or both together — never this service first.
LibreChat carries the matching change: it records the owner each embed was made
under and sends it on delete, with `npm run migrate:embed-owners` to backfill
files embedded before that.

**`entity_id` is unchanged and still caller-asserted.** Agent knowledge bases are
owned by an agent id rather than a user id, so a caller reading one names it via
`entity_id`. That id now *widens* the owner set rather than replacing the
caller's identity — the caller's own scope always remains — but nothing in a
token minted today proves the caller may act for the entity it names. A caller
that knows another owner's id can still name it — on read, to reach that owner's
chunks, and on the ingestion routes, where `entity_id` is what gets stamped as the
owner, to write into that owner's namespace. Deployments exposing this API to
untrusted callers must continue to authorize entity access upstream. Closing this
requires the token to carry the entity authorization, which is a coordinated
change with the callers that mint those tokens and is tracked separately from
this release.

## Setup

### Getting Started

- **Configure `.env` file based on [section below](#environment-variables)**
- **Setup pgvector database:**
  - Run an existing PSQL/PGVector setup, or,
  - Docker: `docker compose up` (also starts RAG API)
    - or, use docker just for DB: `docker compose -f ./db-compose.yaml up`
- **Run API**:
  - Docker: `docker compose up` (also starts PSQL/pgvector)
    - or, use docker just for RAG API: `docker compose -f ./api-compose.yaml up`
  - Local:
    - Make sure to setup `DB_HOST` to the correct database hostname
    - Run the following commands (preferably in a [virtual environment](https://realpython.com/python-virtual-environments-a-primer/))
```bash
pip install -r requirements.txt
uvicorn main:app
```

### Clean Install (Local Development)

To do a clean reinstall of all dependencies (e.g., after updating `requirements.txt`):

```bash
# Remove existing virtual environment and recreate it
rm -rf venv
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

For the lite version (without sentence_transformers/huggingface):

```bash
rm -rf venv
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.lite.txt
```

For Docker, rebuild without cache:

```bash
docker compose build --no-cache
```

### Environment Variables

The following environment variables are required to run the application:

- `RAG_OPENAI_API_KEY`: The API key for OpenAI API Embeddings (if using default settings).
    - Note: `OPENAI_API_KEY` will work but `RAG_OPENAI_API_KEY` will override it in order to not conflict with LibreChat setting.
- `RAG_OPENAI_BASEURL`: (Optional) The base URL for your OpenAI API Embeddings
- `RAG_OPENAI_PROXY`: (Optional) Proxy for OpenAI API Embeddings
    - Note: When using with LibreChat, you can also set `HTTP_PROXY` and `HTTPS_PROXY` environment variables in the `docker-compose.override.yml` file (see [Proxy Configuration](#proxy-configuration) section below)
- `VECTOR_DB_TYPE`: (Optional) select vector database type, default to `pgvector`.
- `POSTGRES_USE_UNIX_SOCKET`: (Optional) Set to "True" when connecting to the PostgreSQL database server with Unix Socket.
- `POSTGRES_DB`: (Optional) The name of the PostgreSQL database, used when `VECTOR_DB_TYPE=pgvector`.
- `POSTGRES_USER`: (Optional) The username for connecting to the PostgreSQL database.
- `POSTGRES_PASSWORD`: (Optional) The password for connecting to the PostgreSQL database.
- `DB_HOST`: (Optional) The hostname or IP address of the PostgreSQL database server.
- `DB_PORT`: (Optional) The port number of the PostgreSQL database server.
- `PGVECTOR_CREATE_EXTENSION`: (Optional) Set to "False" to skip the `CREATE EXTENSION IF NOT EXISTS vector` call on startup. Default is "True". Use this when the `vector` extension is already installed on a managed Postgres (e.g. RDS, Azure Database for PostgreSQL) and the application user is not a superuser.
- `PG_POOL_PRE_PING`: (Optional) Set to "False" to disable SQLAlchemy's pre-ping check. Default is "True". When enabled, the connection pool issues a lightweight `SELECT 1` before handing out a pooled connection, so stale connections dropped by a remote server or middlebox idle timeout are transparently replaced instead of surfacing as query errors. Recommended for any deployment that connects to a remote PostgreSQL instance (managed Postgres, connections that traverse a load balancer, etc.).
- `PG_POOL_RECYCLE`: (Optional) Maximum age in seconds of a pooled connection before it is recycled. Default is "-1" (disabled). Set to a positive value when the server enforces a hard idle or max-lifetime limit (e.g. "1800" for a 30-minute cap).
- `POSTGRES_SCHEMA`: (Optional) Prepend this schema to the Postgres `search_path` so langchain's pgvector tables live in (and are read from) it. Unset by default (uses the user's default schema, typically `public`). Useful when sharing a database with other services — create the schema out-of-band first (`CREATE SCHEMA IF NOT EXISTS <name>; GRANT USAGE, CREATE ON SCHEMA <name> TO <app_user>;`); the RAG API will not create it for you and fails fast at startup if the schema is missing. `public` is always appended to the resulting search path so the `vector` data type stays resolvable when the extension was installed there (the common case). Multiple schemas may be supplied as a comma-separated list (e.g. `myapp,extensions`) when the `vector` extension lives in a non-`public` schema.
- `PGVECTOR_CREATE_LEGACY_INDEXES`: (Optional) Set to "True" to create the legacy `custom_id` and `cmetadata->>'file_id'` indexes on startup. Default is "False".
- `PGVECTOR_MIGRATE_CMETADATA_JSONB`: (Optional) Set to "True" to migrate `langchain_pg_embedding.cmetadata` from JSON to JSONB on startup. Default is "False".
- `PGVECTOR_CREATE_CMETADATA_GIN_INDEX`: (Optional) Set to "True" to create the `cmetadata` JSONB GIN index on startup. Default is "False". The index is created only when `cmetadata` is already JSONB; for a legacy JSON column, also enable `PGVECTOR_MIGRATE_CMETADATA_JSONB` or the index step is skipped.
- `RAG_HOST`: (Optional) The hostname or IP address where the API server will run. Defaults to "0.0.0.0"
- `RAG_PORT`: (Optional) The port number where the API server will run. Defaults to port 8000.
- `JWT_SECRET`: (Optional) The secret key used for verifying JWT tokens for requests.
  - The secret is only used for verification. This basic approach assumes a signed JWT from elsewhere.
  - Omit to run API without requiring authentication
- `TEXT_JWT_SECRET_<SERVICE>`: (Optional, any number) Extra keys that verify tokens for `POST /text` **only**, one variable per service that needs text extraction, e.g. `TEXT_JWT_SECRET_OUTLOOK` and `TEXT_JWT_SECRET_KB`. Such a service then does not need `JWT_SECRET`, which signs tokens for every user on every route (and LibreChat's own logins). On every other route these keys are refused with 401. Generate one with `openssl rand -hex 32`.
  - The token must be signed with HS256 and carry `exp` and a non-empty string `id`. It must not carry `aud`, and `iat`/`nbf` must not be in the future.
  - The service refuses to start if one of these keys is set without `JWT_SECRET` (which would let every request through anyway), is the same as `JWT_SECRET` or another service's key, is shorter than 32 bytes or not valid UTF-8, has quotes or spaces around it (`docker run --env-file` keeps them), or has no service name (`TEXT_JWT_SECRET`). A variable left empty counts as not set.
  - Behind a reverse proxy that adds a path prefix, the proxy must strip it: these keys work only when the service itself sees the path `/text`.
  - The log names the service whose key was used for each request. To revoke a service, remove its variable and restart. To replace a key without an interruption, set the new one under a second name (e.g. `TEXT_JWT_SECRET_OUTLOOK_2`), switch the service over, then remove the old one.
  - A key holder can upload files, and so use Mistral OCR credit, and picks the name of the temporary folder (`id` or `entity_id`) for the upload. No maximum token lifetime is enforced: issue short-lived tokens. `/text` stores nothing and gives no access to stored documents.

- `COLLECTION_NAME`: (Optional) The name of the collection in the vector store. Default value is "testcollection".
- `CHUNK_SIZE`: (Optional) The size of the chunks for text processing. Default value is "1500".
- `CHUNK_OVERLAP`: (Optional) The overlap between chunks during text processing. Default value is "100".
- `EMBEDDING_BATCH_SIZE`: (Optional) Number of document chunks to process per batch. Defaults to `500`; set to `0` to disable batching. Recommended value is `750` for `text-embedding-3-small`.
- `EMBEDDING_MAX_QUEUE_SIZE`: (Optional) Maximum number of batches to buffer in memory during async processing. Default value is "3".
- `PARALLEL_EXECUTION`: (Optional) Maximum number of async embedding/database insertion consumers to run per file when batching is enabled. Default value is "2".
- `RAG_DISTANCE_THRESHOLD`: (Optional, `VECTOR_DB_TYPE=pgvector` only) Drop results whose vector distance is greater than this value, after the top-`k` search. Unset by default (no filtering). Lower distance = more similar, so e.g. `0.5` keeps only hits with distance ≤ 0.5 and discards weaker matches. Useful for reducing downstream LLM token cost when the top-`k` call returns loosely-related chunks. Appropriate values depend on the embedding model and distance strategy — inspect your actual scores before choosing one. Ignored (with a startup warning) under `VECTOR_DB_TYPE=atlas-mongo`, because Atlas returns a similarity score (higher = better) with inverted semantics.
- `RAG_UPLOAD_DIR`: (Optional) The directory where uploaded files are stored. Default value is "./uploads/".
- `DOCX_TEXT_USE_PANDOC`: (Optional) Boolean. When "True" (default), `.docx` files sent to the `/text` endpoint are converted via **pandoc** so tracked changes and comments are preserved (output is Markdown). The embedding path always uses `Docx2txtLoader`. Pandoc only reads OOXML `.docx`; legacy binary `.doc` files are rejected with an error asking you to convert to `.docx`. Requires the `pandoc` binary (already installed in the provided Docker images).
- `DOCX_TEXT_TRACK_CHANGES`: (Optional) pandoc `--track-changes` mode for the `.docx` `/text` path: `all` (default; keep insertions/deletions, record each edit's author/date, and emit comments), `accept` (final text), or `reject` (original text).
- `DOCX_TEXT_INCLUDE_HEADERS_FOOTERS`: (Optional) Boolean. When "True" (default), `.docx` headers/footers (matter numbers, "PRIVILEGED & CONFIDENTIAL", "DRAFT", etc.) — which pandoc drops — are extracted via python-docx and prepended to the `/text` output. Headers/footers holding nothing but a page number ("4", "Page 4 of 10") are skipped.
- `DOCX_TEXT_TABLE_STYLE`: (Optional) `compact` (default) or `grid`. Pandoc's own Markdown writer pads every cell of every row out to the width of the longest line in its column; with `--wrap=none` a single long clause can therefore inflate a whole contract table many times over, most of the output being spaces and `+---+` rules. `compact` disables grid/multiline/simple tables, so pandoc writes unpadded pipe tables and falls back to an HTML `<table>` only for cells holding block content. On bilingual contract tables this cuts the extracted text by 55-82% with no loss of content, tracked changes included. Set `grid` to restore pandoc's default table output; pair it with `DOCX_TEXT_CLEANUP=False`, since grid tables encode their columns as character positions and a cleanup that shortens a row shifts its `|` delimiters off the `+---+` rule (the service warns at startup if you set one without the other); reproducing the pre-fix output byte for byte also needs `DOCX_TEXT_CLEANUP=False` and `DOCX_TEXT_STRIP_HEADING_ANCHORS=False`, which are independent settings.
- `DOCX_TEXT_CLEANUP`: (Optional) Boolean. When "True" (default), the extracted Markdown is stripped of noise that carries no content: table columns that are empty in every row, empty tracked-change spans (a deleted space still costs ~70 bytes of author/date metadata), runs of blank lines from Word spacer paragraphs, and invisible characters (NBSP, soft hyphen, zero-width). Tracked changes that carry text keep their author and date untouched, and comments are preserved.
- `DOCX_TEXT_STRIP_HEADING_ANCHORS`: (Optional) Boolean. When "True" (default), the anchors pandoc derives from Word bookmarks (`# Heading {#_Toc123456789}`) are omitted — they are Word-internal TOC/cross-reference ids, not document content.
- `DOCX_TEXT_DROP_TOC`: (Optional) Boolean. When "True", a Word-generated table of contents (the block of links to `#_Toc` bookmarks) is dropped from the extracted text. Defaults to "False", since in some documents the TOC is the only outline of the agreement.

> **Upgrading:** these defaults change what `/text` returns for `.docx` files — tables come back as pipe tables (or an HTML `<table>` for cells holding block content) instead of padded grid tables, and the cleanup pass runs. Anything downstream that depends on the previous Markdown shape byte for byte — a prompt template keyed on grid tables, or a stored extraction being compared against a fresh one — sees different text. Set `DOCX_TEXT_TABLE_STYLE=grid`, `DOCX_TEXT_CLEANUP=False` and `DOCX_TEXT_STRIP_HEADING_ANCHORS=False` to keep the old output.
- `EMAIL_INCLUDE_HEADERS`: (Optional) Boolean. When "True" (default), the From/To/Cc/Subject/Date headers are prepended to extracted email text for `.eml` and `.msg` files. Set "False" to extract the body only.
- `MISTRAL_API_KEY`: (Optional) API key for Mistral OCR, used for PDFs and standalone images. OCR is unavailable without it.
- `MISTRAL_OCR_MODEL`: (Optional) Mistral OCR model. Default value is `mistral-ocr-latest`.
- `MISTRAL_SERVER_URL`: (Optional) Base URL of the Mistral API. Leave unset for the SDK default (`https://api.mistral.ai`); set `https://api.eu.mistral.ai` to keep OCR traffic on Mistral's [EU regional endpoint](https://docs.mistral.ai/inference/regional-inference). Regional endpoints don't offer the Files API, which is fine here: documents and images are sent inline as base64. Confirm with Mistral that your OCR model is served on the regional endpoint before relying on it.
    - Note: LibreChat's own `mistral_ocr` strategy uploads through the Files API, so on an EU-only deployment route PDFs and images to this service's `/text` endpoint instead.
    - For EU embeddings as well, point `RAG_OPENAI_BASEURL` at an EU OpenAI-compatible endpoint (e.g. `https://eu.openrouter.ai/api/v1`) with a non-OpenAI model such as `mistralai/mistral-embed-2312` (1024 dimensions), and set `RAG_CHECK_EMBEDDING_CTX_LENGTH=False`: with the check on, inputs are sent as OpenAI tiktoken token IDs, which non-OpenAI models don't accept. Switching embedding models requires re-indexing existing files (see `EMBEDDINGS_DIMENSIONS`).
- Standalone image uploads (`.png`, `.jpg/.jpeg`, `.gif`, `.bmp`, `.tif/.tiff`, `.webp`) — including multi-page TIFF — are run through **Mistral OCR**, yielding one result per page. Requires `MISTRAL_API_KEY` (same key used for PDF OCR). This is separate from PDF handling; images embedded inside PDFs are covered by `MISTRAL_OCR_EMBEDDED_IMAGES` below.
- `CONTAINER_MAX_ATTACHMENTS`: (Optional) Max number of attached files read from one data-box message (`.zfo`); the rest are listed in the envelope as not read. `0` means no limit. Default value is `100`.
- `CONTAINER_MAX_TOTAL_BYTES`: (Optional) Max total decoded size, in bytes, of the attached files read from one data-box message; files past it are listed as not read. `0` means no limit. Default value is `104857600` (100 MiB).
- `TEXT_EXTRACTION_MAX_CHARS`: (Optional) Most characters of text `POST /text` returns for one file; a longer text is refused with a 413 that names its size and the limit. `0` or less means no limit. Default value is `0`.
- `IMAGE_OCR_MAX_PAGES`: (Optional) Max number of frames/pages of a single image upload (e.g. animated GIF or large multi-page TIFF) sent to OCR; frames beyond the cap are skipped with a warning. Default value is `100`.
- `MISTRAL_OCR_EMBEDDED_IMAGES`: (Optional) Boolean. Mistral OCR returns only a placeholder (`![img-0.jpeg](img-0.jpeg)`) for a raster image embedded in a PDF page, such as a photo or scan of a page, and does not read the text inside it. When "True" (default), those images are extracted, OCR'd in a second Mistral call each, and the recognized text replaces the placeholder. **Each embedded image is billed as an extra OCR page**; set "False" to OCR only the PDF itself. If an image's OCR call fails, its placeholder is kept and the document still loads.
- `MISTRAL_OCR_IMAGE_MIN_SIZE`: (Optional) Minimum image size in pixels for an embedded image to be extracted, so logos and icons are skipped. Default value is `100`.
- `MISTRAL_OCR_MAX_EXTRACTED_IMAGES`: (Optional) Max number of embedded images Mistral extracts per document (minimum `1`), before any filtering; this bounds the size of the OCR response. A warning is logged when the document has more, and the later images are not extracted. Default value is `200`.
- `MISTRAL_OCR_MAX_EMBEDDED_IMAGES`: (Optional) Max number of distinct embedded images OCR'd per document (minimum `1`), i.e. the number of extra billed OCR calls. It is applied after the page-fraction filter and the removal of identical images, in page order; a warning is logged when the document has more, and the extra images are left as placeholders. Default value is `50`.
- `MISTRAL_OCR_IMAGE_MIN_PAGE_FRACTION`: (Optional) Embedded images covering less than this fraction of their page (`0` to `1`) are not OCR'd and keep their placeholder, so letterheads and logos repeated on every page cost nothing. Set to `0` to OCR every extracted image. Skipped images are logged at debug level. Identical images are always OCR'd only once per document. Default value is `0.1`.
- `MISTRAL_OCR_IMAGE_CONCURRENCY`: (Optional) Max number of embedded-image OCR calls in flight at once across all documents and requests (minimum `1`); it is also the parallelism within a single document. Default value is `4`.
- `DEBUG_RAG_API`: (Optional) Set to "True" to show more verbose logging output in the server console, and to enable postgresql database routes
- `DEBUG_PGVECTOR_QUERIES`: (Optional) Set to "True" to enable detailed PostgreSQL query logging for pgvector operations. Useful for debugging performance issues with vector database queries.
- `CONSOLE_JSON`: (Optional) Set to "True" to log as json for Cloud Logging aggregations
- `EMBEDDINGS_PROVIDER`: (Optional) either "openai", "bedrock", "azure", "huggingface", "huggingfacetei", "google_genai", "vertexai", or "ollama", where "huggingface" uses sentence_transformers; defaults to "openai"
- `EMBEDDINGS_MODEL`: (Optional) Set a valid embeddings model to use from the configured provider.
    - **Defaults**
    - openai: "text-embedding-3-small"
    - azure: "text-embedding-3-small" (will be used as your Azure Deployment)
    - huggingface: "sentence-transformers/all-MiniLM-L6-v2"
    - huggingfacetei: "http://huggingfacetei:3000". Hugging Face TEI uses model defined on TEI service launch.
    - vertexai: "gemini-embedding-001"
    - ollama: "nomic-embed-text"
    - bedrock: "amazon.titan-embed-text-v1"
    - google_genai: "gemini-embedding-001"
- `EMBEDDINGS_CHUNK_SIZE`: (Optional) The chunk size used by the OpenAI and Azure embeddings clients to limit the number of inputs per request. Default value is `200`.
- `EMBEDDINGS_DIMENSIONS`: (Optional) Output vector size to request from the embedding model. Only honored by the `openai` and `azure` providers, and only supported by `text-embedding-3-*` models. Leave unset to use the model's native dimensionality (1536 for `text-embedding-3-small`, 3072 for `text-embedding-3-large`). Setting a smaller value (e.g. `512`, `1024`) trades some retrieval quality for lower storage cost and faster similarity search. Note: do not change this on an existing collection — all vectors in a `pgvector` column must share the same dimensionality.
- `RAG_AZURE_OPENAI_API_VERSION`: (Optional) Default is `2023-05-15`. The version of the Azure OpenAI API.
- `RAG_AZURE_OPENAI_API_KEY`: (Optional) The API key for Azure OpenAI service.
    - Note: `AZURE_OPENAI_API_KEY` will work but `RAG_AZURE_OPENAI_API_KEY` will override it in order to not conflict with LibreChat setting.
- `RAG_AZURE_OPENAI_ENDPOINT`: (Optional) The endpoint URL for Azure OpenAI service, including the resource.
    - Example: `https://YOUR_RESOURCE_NAME.openai.azure.com`.
    - Note: `AZURE_OPENAI_ENDPOINT` will work but `RAG_AZURE_OPENAI_ENDPOINT` will override it in order to not conflict with LibreChat setting.
- `HF_TOKEN`: (Optional) if needed for `huggingface` option.
- `OLLAMA_BASE_URL`: (Optional) defaults to `http://ollama:11434`.
- `ATLAS_SEARCH_INDEX`: (Optional) the name of the vector search index if using Atlas MongoDB, defaults to `vector_index`
- `MONGO_VECTOR_COLLECTION`: Deprecated for MongoDB, please use `ATLAS_SEARCH_INDEX` and `COLLECTION_NAME`
- `AWS_DEFAULT_REGION`: (Optional) defaults to `us-east-1`
- `AWS_ACCESS_KEY_ID`: (Optional) needed for bedrock embeddings
- `AWS_SECRET_ACCESS_KEY`: (Optional) needed for bedrock embeddings
- `GOOGLE_API_KEY`, `GOOGLE_KEY`, `RAG_GOOGLE_API_KEY`: (Optional) Google API key for Google GenAI embeddings. Priority order: RAG_GOOGLE_API_KEY > GOOGLE_KEY > GOOGLE_API_KEY
- `AWS_SESSION_TOKEN`: (Optional) may be needed for bedrock embeddings
- `GOOGLE_APPLICATION_CREDENTIALS`: (Optional) needed for Google VertexAI embeddings. This should be a path to a service account credential file in JSON format.
- `GOOGLE_CLOUD_PROJECT`: (Optional) Google Cloud project ID, needed for VertexAI embeddings.
- `GOOGLE_CLOUD_LOCATION`: (Optional) Google Cloud region for VertexAI embeddings. Defaults to `us-central1`.
- `RAG_CHECK_EMBEDDING_CTX_LENGTH` (Optional) Default is true, disabling this will send raw input to the embedder, use this for custom embedding models.

Make sure to set these environment variables before running the application. You can set them in a `.env` file or as system environment variables.

### Embedding Batch Processing

For large files, you can enable batched embedding processing to reduce memory consumption. This is particularly useful in memory-constrained environments like Kubernetes pods with memory limits.

#### Configuration

| Variable | Default | Description |
|----------|---------|-------------|
| `EMBEDDING_BATCH_SIZE` | `500` | Number of document chunks to process per batch. `0` disables batching (original behavior). |
| `EMBEDDING_MAX_QUEUE_SIZE` | `3` | Maximum number of batches to buffer in memory during async processing. |
| `PARALLEL_EXECUTION` | `2` | Maximum number of async embedding/database insertion consumers per file when batching is enabled. |

#### Recommended Settings

For `text-embedding-3-small` model:
- `EMBEDDING_BATCH_SIZE=750` - Good balance of throughput and memory

For memory-constrained environments (< 2GB RAM):
- `EMBEDDING_BATCH_SIZE=100-250`

For high-throughput environments:
- `EMBEDDING_BATCH_SIZE=1000-2000`
- `EMBEDDING_MAX_QUEUE_SIZE=5`
- Increase `PARALLEL_EXECUTION` cautiously; it applies per active file upload.

#### Behavior

When `EMBEDDING_BATCH_SIZE > 0`:
- Documents are processed in batches of the specified size
- Up to `PARALLEL_EXECUTION` batches for the same file can be embedded and inserted concurrently
- `PARALLEL_EXECUTION` is per request/file. Total process concurrency can be roughly `active uploads * PARALLEL_EXECUTION`, bounded indirectly by `RAG_THREAD_POOL_SIZE` and downstream provider/database limits
- On failure, remaining batch work is stopped and successfully inserted documents are rolled back
- Memory usage is bounded by queued plus active batches, roughly `EMBEDDING_BATCH_SIZE * (EMBEDDING_MAX_QUEUE_SIZE + PARALLEL_EXECUTION)`
- Ingestion lifecycle logs include route, user, file, chunk count, file size, elapsed time, and selected process memory context. Per-batch queue/insert progress is logged at debug level

When `EMBEDDING_BATCH_SIZE <= 0`:
- All documents are processed at once (original behavior)
- Better for small files or memory-rich environments

### Use Atlas MongoDB as Vector Database

Instead of using the default pgvector, we could use [Atlas MongoDB](https://www.mongodb.com/products/platform/atlas-vector-search) as the vector database. To do so, set the following environment variables

```env
VECTOR_DB_TYPE=atlas-mongo
ATLAS_MONGO_DB_URI=<mongodb+srv://...>
COLLECTION_NAME=<vector collection>
ATLAS_SEARCH_INDEX=<vector search index>
```

The `ATLAS_MONGO_DB_URI` could be the same or different from what is used by LibreChat. Even if it is the same, the `$COLLECTION_NAME` collection needs to be a completely new one, separate from all collections used by LibreChat. In addition,  create a vector search index for collection above (remember to assign `$ATLAS_SEARCH_INDEX`) with the following json:

```json
{
  "fields": [
    {
      "numDimensions": 1536,
      "path": "embedding",
      "similarity": "cosine",
      "type": "vector"
    },
    {
      "path": "file_id",
      "type": "filter"
    },
    {
      "path": "user_id",
      "type": "filter"
    }
  ]
}
```

Follow one of the [four documented methods](https://www.mongodb.com/docs/atlas/atlas-vector-search/create-index/#procedure) to create the vector index.

> **Upgrading an existing Atlas deployment:** `user_id` is a required filter field
> as of the release described under [Retrieval scope](#retrieval-scope). Retrieval
> now filters on it, and Atlas Vector Search rejects a `$vectorSearch` pre-filter on
> a path the index does not declare — so add it to the index definition **before**
> deploying, or `/query` and `/query_multiple` will start returning errors.

#### Create a `file_id` Index (recommended)

We recommend creating a standard MongoDB index on `file_id` to keep lookups fast. After creating the collection, run the following once (via Atlas UI, Compass, or `mongosh`):

```javascript
db.getCollection("<COLLECTION_NAME>").createIndex({ file_id: 1 })
```

Replace `<COLLECTION_NAME>` with the same collection used by the RAG API. This ensures lookups remain fast even as the number of embedded documents grows.


### Proxy Configuration

When using the RAG API with LibreChat and you need to configure proxy settings, you can set the `HTTP_PROXY` and `HTTPS_PROXY` environment variables in the [`docker-compose.override.yml`](https://www.librechat.ai/docs/configuration/docker_override) file (from the LibreChat repository):

```yaml
rag_api:
    environment:
        - HTTP_PROXY=<your-proxy>
        - HTTPS_PROXY=<your-proxy>
```

This configuration will ensure that all HTTP/HTTPS requests from the RAG API container are routed through your specified proxy server.


### Cloud Installation Settings:

#### AWS:
Make sure your RDS Postgres instance adheres to this requirement:

`The pgvector extension version 0.5.0 is available on database instances in Amazon RDS running PostgreSQL 15.4-R2 and higher, 14.9-R2 and higher, 13.12-R2 and higher, and 12.16-R2 and higher in all applicable AWS Regions, including the AWS GovCloud (US) Regions.`

In order to setup RDS Postgres with RAG API, you can follow these steps:

* Create a RDS Instance/Cluster using the provided [AWS Documentation](https://docs.aws.amazon.com/AmazonRDS/latest/UserGuide/USER_CreateDBInstance.html).
* Login to the RDS Cluster using the Endpoint connection string from the RDS Console or from your IaC Solution output.
* The login is via the *Master User*.
* Create a dedicated database for rag_api:
``` create database rag_api;```.
* Create a dedicated user\role for that database:
``` create role rag;```

* Switch to the database you just created: ```\c rag_api```
* Enable the Vector extension: ```create extension vector;```
* Use the documentation provided above to set up the connection string to the RDS Postgres Instance\Cluster.

Notes:
  * Even though you're logging with a Master user, it doesn't have all the super user privileges, that's why we cannot use the command: ```create role x with superuser;```
  * If you do not enable the extension, rag_api service will throw an error that it cannot create the extension due to the note above.

### Dev notes:

#### Running Tests

##### Prerequisites

Install test dependencies:

```bash
pip install -r test_requirements.txt
```

##### Running All Tests

```bash
# Run all tests
pytest

# Run with verbose output
pytest -v

# Run with coverage (if pytest-cov is installed)
pytest --cov=app
```

##### Running Specific Test Files

```bash
# Run batch processing unit tests
pytest tests/test_batch_processing.py -v

# Run batch processing integration tests (memory optimization tests)
pytest tests/test_batch_processing_integration.py -v

# Run main API tests
pytest tests/test_main.py -v
```

##### Running Tests by Category

```bash
# Run only integration tests (marked with @pytest.mark.integration)
pytest -m integration -v

# Skip integration tests
pytest -m "not integration" -v

# Run only async tests
pytest -k "async" -v
```

##### Test Categories

| Test File | Description |
|-----------|-------------|
| `test_batch_processing.py` | Unit tests for batch processing functions |
| `test_batch_processing_integration.py` | Memory optimization and integration tests |
| `test_main.py` | API endpoint tests |
| `test_config.py` | Configuration tests |
| `test_middleware.py` | Middleware tests |
| `test_models.py` | Model tests |

##### Memory Optimization Tests

The `test_batch_processing_integration.py` file includes tests that verify the memory optimization behavior:

- **`test_memory_bounded_by_batch_size`**: Verifies that the number of documents in memory at any time is bounded by `EMBEDDING_BATCH_SIZE`
- **`test_memory_tracking_with_tracemalloc`**: Uses Python's `tracemalloc` to monitor memory usage during batch processing
- **`test_sync_memory_bounded_by_batch_size`**: Same verification for the synchronous code path

Run memory tests specifically:

```bash
pytest tests/test_batch_processing_integration.py::TestMemoryOptimization -v
pytest tests/test_batch_processing_integration.py::TestSyncBatchedMemory -v
```

#### Installing pre-commit formatter

Run the following commands to install pre-commit formatter, which uses [black](https://github.com/psf/black) code formatter:

```bash
pip install pre-commit
pre-commit install
```

