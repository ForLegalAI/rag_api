# app/config.py
import os
import json
import boto3
import logging
import urllib.parse
from enum import Enum
from datetime import datetime
from dotenv import find_dotenv, load_dotenv
from starlette.middleware.base import BaseHTTPMiddleware

from app.services.vector_store.factory import get_vector_store

load_dotenv(find_dotenv())


class VectorDBType(Enum):
    PGVECTOR = "pgvector"
    ATLAS_MONGO = "atlas-mongo"


class EmbeddingsProvider(Enum):
    OPENAI = "openai"
    AZURE = "azure"
    HUGGINGFACE = "huggingface"
    HUGGINGFACETEI = "huggingfacetei"
    OLLAMA = "ollama"
    BEDROCK = "bedrock"
    GOOGLE_GENAI = "google_genai"
    GOOGLE_VERTEXAI = "vertexai"


def get_env_variable(
    var_name: str, default_value: str = None, required: bool = False
) -> str:
    value = os.getenv(var_name)
    if value is None:
        if default_value is None and required:
            raise ValueError(f"Environment variable '{var_name}' not found.")
        return default_value
    return value


RAG_HOST = os.getenv("RAG_HOST", "0.0.0.0")
RAG_PORT = int(os.getenv("RAG_PORT", 8000))

RAG_UPLOAD_DIR = get_env_variable("RAG_UPLOAD_DIR", "./uploads/")
if not os.path.exists(RAG_UPLOAD_DIR):
    os.makedirs(RAG_UPLOAD_DIR, exist_ok=True)

VECTOR_DB_TYPE = VectorDBType(
    get_env_variable("VECTOR_DB_TYPE", VectorDBType.PGVECTOR.value)
)
POSTGRES_USE_UNIX_SOCKET = (
    get_env_variable("POSTGRES_USE_UNIX_SOCKET", "False").lower() == "true"
)
POSTGRES_DB = get_env_variable("POSTGRES_DB", "mydatabase")
POSTGRES_USER = get_env_variable("POSTGRES_USER", "myuser")
POSTGRES_PASSWORD = get_env_variable("POSTGRES_PASSWORD", "mypassword")
DB_HOST = get_env_variable("DB_HOST", "db")
DB_PORT = get_env_variable("DB_PORT", "5432")
PGVECTOR_CREATE_EXTENSION = get_env_variable(
    "PGVECTOR_CREATE_EXTENSION", "True"
).lower() in ("true", "1", "yes", "on")
PG_POOL_PRE_PING = get_env_variable("PG_POOL_PRE_PING", "True").lower() in (
    "true",
    "1",
    "yes",
    "on",
)
PG_POOL_RECYCLE = int(get_env_variable("PG_POOL_RECYCLE", "-1"))
POSTGRES_SCHEMA = get_env_variable("POSTGRES_SCHEMA", None) or None
COLLECTION_NAME = get_env_variable("COLLECTION_NAME", "testcollection")
ATLAS_MONGO_DB_URI = get_env_variable(
    "ATLAS_MONGO_DB_URI", "mongodb://127.0.0.1:27018/LibreChat"
)
ATLAS_SEARCH_INDEX = get_env_variable("ATLAS_SEARCH_INDEX", "vector_index")
MONGO_VECTOR_COLLECTION = get_env_variable(
    "MONGO_VECTOR_COLLECTION", None
)  # Deprecated, backwards compatability
CHUNK_SIZE = int(get_env_variable("CHUNK_SIZE", "1500"))
CHUNK_OVERLAP = int(get_env_variable("CHUNK_OVERLAP", "100"))
PARALLEL_EXECUTION = int(get_env_variable("PARALLEL_EXECUTION", "2"))

# Batch processing configuration for memory-constrained environments.
# When EMBEDDING_BATCH_SIZE > 0, documents are processed in batches to reduce
# peak memory usage. This is useful for Kubernetes pods with memory limits.
#
# Trade-offs:
# - Smaller batch size = lower memory, more DB round trips
# - Larger batch size = higher memory, fewer DB round trips
# - 0 = disable batching, process all at once
#
# Default of 500 is conservative and works well for most embedding providers.
# Increase to 750 for higher throughput at the cost of higher peak memory.
EMBEDDING_BATCH_SIZE = int(get_env_variable("EMBEDDING_BATCH_SIZE", "500"))

# Maximum number of batches to buffer in memory during async processing.
# Higher values allow more parallelism but use more memory.
EMBEDDING_MAX_QUEUE_SIZE = int(get_env_variable("EMBEDDING_MAX_QUEUE_SIZE", "3"))

if POSTGRES_USE_UNIX_SOCKET:
    connection_suffix = f"{urllib.parse.quote_plus(POSTGRES_USER)}:{urllib.parse.quote_plus(POSTGRES_PASSWORD)}@/{urllib.parse.quote_plus(POSTGRES_DB)}?host={urllib.parse.quote_plus(DB_HOST)}"
else:
    connection_suffix = f"{urllib.parse.quote_plus(POSTGRES_USER)}:{urllib.parse.quote_plus(POSTGRES_PASSWORD)}@{DB_HOST}:{DB_PORT}/{urllib.parse.quote_plus(POSTGRES_DB)}"

CONNECTION_STRING = f"postgresql+psycopg2://{connection_suffix}"
DSN = f"postgresql://{connection_suffix}"

## Logging

HTTP_RES = "http_res"
HTTP_REQ = "http_req"

logger = logging.getLogger()

debug_mode = os.getenv("DEBUG_RAG_API", "False").lower() in (
    "true",
    "1",
    "yes",
    "y",
    "t",
)
console_json = get_env_variable("CONSOLE_JSON", "False").lower() == "true"

if debug_mode:
    logger.setLevel(logging.DEBUG)
else:
    logger.setLevel(logging.INFO)

if console_json:

    class JsonFormatter(logging.Formatter):
        def __init__(self):
            super(JsonFormatter, self).__init__()

        def format(self, record):
            json_record = {}

            json_record["message"] = record.getMessage()

            if HTTP_REQ in record.__dict__:
                json_record[HTTP_REQ] = record.__dict__[HTTP_REQ]

            if HTTP_RES in record.__dict__:
                json_record[HTTP_RES] = record.__dict__[HTTP_RES]

            if record.levelno == logging.ERROR and record.exc_info:
                json_record["exception"] = self.formatException(record.exc_info)

            timestamp = datetime.fromtimestamp(record.created)
            json_record["timestamp"] = timestamp.isoformat()

            # add level
            json_record["level"] = record.levelname
            json_record["filename"] = record.filename
            json_record["lineno"] = record.lineno
            json_record["funcName"] = record.funcName
            json_record["module"] = record.module
            json_record["threadName"] = record.threadName

            return json.dumps(json_record)

    formatter = JsonFormatter()
else:
    formatter = logging.Formatter(
        "%(asctime)s - %(name)s - %(levelname)s - %(message)s"
    )

handler = logging.StreamHandler()  # or logging.FileHandler("app.log")
handler.setFormatter(formatter)
logger.addHandler(handler)


class LogMiddleware(BaseHTTPMiddleware):
    async def dispatch(self, request, call_next):
        response = await call_next(request)

        logger_method = logger.info

        if str(request.url).endswith("/health"):
            logger_method = logger.debug

        logger_method(
            f"Request {request.method} {request.url} - {response.status_code}",
            extra={
                HTTP_REQ: {"method": request.method, "url": str(request.url)},
                HTTP_RES: {"status_code": response.status_code},
            },
        )

        return response


logging.getLogger("uvicorn.access").disabled = True

## Credentials

OPENAI_API_KEY = get_env_variable("OPENAI_API_KEY", "")
RAG_OPENAI_API_KEY = get_env_variable("RAG_OPENAI_API_KEY", OPENAI_API_KEY)
RAG_OPENAI_BASEURL = get_env_variable("RAG_OPENAI_BASEURL", None)
RAG_OPENAI_PROXY = get_env_variable("RAG_OPENAI_PROXY", None)
AZURE_OPENAI_API_KEY = get_env_variable("AZURE_OPENAI_API_KEY", "")
RAG_AZURE_OPENAI_API_VERSION = get_env_variable("RAG_AZURE_OPENAI_API_VERSION", None)
RAG_AZURE_OPENAI_API_KEY = get_env_variable(
    "RAG_AZURE_OPENAI_API_KEY", AZURE_OPENAI_API_KEY
)
AZURE_OPENAI_ENDPOINT = get_env_variable("AZURE_OPENAI_ENDPOINT", "")
RAG_AZURE_OPENAI_ENDPOINT = get_env_variable(
    "RAG_AZURE_OPENAI_ENDPOINT", AZURE_OPENAI_ENDPOINT
).rstrip("/")
HF_TOKEN = get_env_variable("HF_TOKEN", "")
OLLAMA_BASE_URL = get_env_variable("OLLAMA_BASE_URL", "http://ollama:11434")
AWS_ACCESS_KEY_ID = get_env_variable("AWS_ACCESS_KEY_ID", "")
AWS_SECRET_ACCESS_KEY = get_env_variable("AWS_SECRET_ACCESS_KEY", "")
GOOGLE_API_KEY = get_env_variable("GOOGLE_API_KEY", "")
GOOGLE_KEY = get_env_variable("GOOGLE_KEY", GOOGLE_API_KEY)
RAG_GOOGLE_API_KEY = get_env_variable("RAG_GOOGLE_API_KEY", GOOGLE_KEY)
AWS_SESSION_TOKEN = get_env_variable("AWS_SESSION_TOKEN", "")
GOOGLE_APPLICATION_CREDENTIALS = get_env_variable("GOOGLE_APPLICATION_CREDENTIALS", "")
# Mistral OCR settings
MISTRAL_API_KEY = get_env_variable("MISTRAL_API_KEY", "")
MISTRAL_OCR_MODEL = get_env_variable("MISTRAL_OCR_MODEL", "mistral-ocr-latest")
# Override the Mistral API base URL, e.g. https://api.eu.mistral.ai for EU-only
# deployments. Empty keeps the SDK default (https://api.mistral.ai).
MISTRAL_SERVER_URL = get_env_variable("MISTRAL_SERVER_URL", "").rstrip("/")
# Mistral OCR returns only a placeholder (![img-0.jpeg](img-0.jpeg)) for a raster
# image embedded in a PDF page, without transcribing the text inside it. When
# enabled, the extracted images are requested and OCR'd separately, and the
# recognized text replaces the placeholder. Every image costs one extra OCR page.
MISTRAL_OCR_EMBEDDED_IMAGES = (
    get_env_variable("MISTRAL_OCR_EMBEDDED_IMAGES", "True").lower() == "true"
)
# Smallest image side (pixels) Mistral extracts, so logos/icons aren't OCR'd.
MISTRAL_OCR_IMAGE_MIN_SIZE = max(
    0, int(get_env_variable("MISTRAL_OCR_IMAGE_MIN_SIZE", "100"))
)
# Max embedded images Mistral extracts per document (minimum 1), before any
# filtering. This bounds the size of the OCR response; images beyond it are not
# extracted at all.
MISTRAL_OCR_MAX_EXTRACTED_IMAGES = max(
    1, int(get_env_variable("MISTRAL_OCR_MAX_EXTRACTED_IMAGES", "200"))
)
# Max distinct embedded images OCR'd per document (minimum 1), counted after the
# page-fraction filter and the dedupe. Each one is a billed OCR call.
MISTRAL_OCR_MAX_EMBEDDED_IMAGES = max(
    1, int(get_env_variable("MISTRAL_OCR_MAX_EMBEDDED_IMAGES", "50"))
)
# Embedded images covering less than this fraction of their page (0-1) are not
# OCR'd, so letterheads and logos repeated on every page cost nothing. 0 disables.
# Applied before MISTRAL_OCR_MAX_EMBEDDED_IMAGES, so skipped images don't count.
MISTRAL_OCR_IMAGE_MIN_PAGE_FRACTION = min(
    1.0,
    max(0.0, float(get_env_variable("MISTRAL_OCR_IMAGE_MIN_PAGE_FRACTION", "0.1"))),
)
# Max embedded-image OCR calls in flight at once across all documents and
# requests (minimum 1); also the parallelism within a single document.
MISTRAL_OCR_IMAGE_CONCURRENCY = max(
    1, int(get_env_variable("MISTRAL_OCR_IMAGE_CONCURRENCY", "4"))
)

# DOCX handling for the /text endpoint: when enabled, .docx files are converted
# via pandoc so tracked changes and comments are preserved (the embedding path
# keeps using Docx2txtLoader). DOCX_TEXT_TRACK_CHANGES maps to pandoc's
# --track-changes flag: "all" keeps insertions/deletions and emits comments,
# "accept" yields the final text, "reject" yields the original.
DOCX_TEXT_USE_PANDOC = (
    get_env_variable("DOCX_TEXT_USE_PANDOC", "True").lower() == "true"
)
DOCX_TEXT_TRACK_CHANGES = get_env_variable("DOCX_TEXT_TRACK_CHANGES", "all")
# Prepend document headers/footers (matter numbers, "PRIVILEGED & CONFIDENTIAL",
# "DRAFT", etc.) to the pandoc-extracted .docx text, since pandoc drops them.
DOCX_TEXT_INCLUDE_HEADERS_FOOTERS = (
    get_env_variable("DOCX_TEXT_INCLUDE_HEADERS_FOOTERS", "True").lower() == "true"
)

# How pandoc renders .docx tables in the extracted Markdown.
#   "compact" (default): pipe tables, falling back to HTML <table> only for cells
#       holding block content. Cells are never padded.
#   "grid": pandoc's default grid/simple tables, which pad every cell of every row
#       to the width of the longest line in that column. Combined with --wrap=none
#       a single long clause can blow a bilingual contract table up to many times
#       its content size; kept as an escape hatch. Reproducing the pre-fix output
#       byte for byte also needs DOCX_TEXT_CLEANUP=False and
#       DOCX_TEXT_STRIP_HEADING_ANCHORS=False, which are independent of this.
# Unrecognised values fall back to "compact" with a warning rather than failing
# boot: this knob is cosmetic, unlike VECTOR_DB_TYPE. The warning matters because
# "grid" is the escape hatch — a typo or a stray space in an .env file would
# otherwise silently leave the caller on the very behaviour they opted out of.
DOCX_TEXT_TABLE_STYLES = ("compact", "grid")
DOCX_TEXT_TABLE_STYLE = (
    get_env_variable("DOCX_TEXT_TABLE_STYLE", "compact").strip().lower()
)
if DOCX_TEXT_TABLE_STYLE not in DOCX_TEXT_TABLE_STYLES:
    logger.warning(
        "Unrecognised DOCX_TEXT_TABLE_STYLE %r; expected one of %s. Using 'compact'.",
        DOCX_TEXT_TABLE_STYLE,
        ", ".join(DOCX_TEXT_TABLE_STYLES),
    )
    DOCX_TEXT_TABLE_STYLE = "compact"

# Post-process the pandoc Markdown to remove noise that carries no content:
# table columns that are empty in every row, empty tracked-change spans (a deleted
# space still costs ~70 bytes of author/date metadata), runs of blank lines, and
# invisible characters (NBSP, soft hyphen, zero-width). Tracked changes that do
# carry text keep their author and date untouched.
DOCX_TEXT_CLEANUP = get_env_variable("DOCX_TEXT_CLEANUP", "True").lower() == "true"

# Grid tables encode their columns as character positions, so any cleanup that
# shortens a row leaves its "|" delimiters no longer under the "+---+" rule. The
# two settings are independent by design, and someone reaching for the grid escape
# hatch keeps cleanup's default "True" without meaning to, so say so once at boot.
if DOCX_TEXT_TABLE_STYLE == "grid" and DOCX_TEXT_CLEANUP:
    logger.warning(
        "DOCX_TEXT_TABLE_STYLE=grid with DOCX_TEXT_CLEANUP=True: cleanup can shift "
        "a grid table's column boundaries. Set DOCX_TEXT_CLEANUP=False alongside it."
    )

# Drop the heading anchors pandoc derives from Word bookmarks ("# Heading
# {#_Toc123456789}"). These are Word-internal TOC/cross-reference ids, not content.
DOCX_TEXT_STRIP_HEADING_ANCHORS = (
    get_env_variable("DOCX_TEXT_STRIP_HEADING_ANCHORS", "True").lower() == "true"
)

# Drop a Word-generated table of contents (the block of links to #_Toc bookmarks).
# Off by default: in some documents the TOC is the only outline of the agreement.
DOCX_TEXT_DROP_TOC = get_env_variable("DOCX_TEXT_DROP_TOC", "False").lower() == "true"

# Email (.eml/.msg) extraction: prepend key headers (From/To/Subject/Date) to the
# extracted body text so downstream parsing has the message context.
EMAIL_INCLUDE_HEADERS = (
    get_env_variable("EMAIL_INCLUDE_HEADERS", "True").lower() == "true"
)

# Cap how many frames/pages of a single image upload (e.g. animated GIF or a
# large multi-page TIFF) are sent to OCR, to bound cost/latency. Frames beyond
# the cap are skipped with a warning.
IMAGE_OCR_MAX_PAGES = int(get_env_variable("IMAGE_OCR_MAX_PAGES", "100"))

# Files that contain files (a Czech data-box message, .zfo): how many attached
# files one upload may have read, and how many decoded bytes in all. Attachments
# past either limit are listed as not read; the rest of the message still loads.
CONTAINER_MAX_ATTACHMENTS = int(get_env_variable("CONTAINER_MAX_ATTACHMENTS", "100"))
CONTAINER_MAX_TOTAL_BYTES = int(
    get_env_variable("CONTAINER_MAX_TOTAL_BYTES", str(100 * 1024 * 1024))
)

# Most characters of text POST /text returns for one file; a longer text is
# refused with a 413 that names both sizes, never cut. 0 means no limit.
TEXT_EXTRACTION_MAX_CHARS = int(get_env_variable("TEXT_EXTRACTION_MAX_CHARS", "0") or 0)

env_value = get_env_variable("RAG_CHECK_EMBEDDING_CTX_LENGTH", "True").lower()
RAG_CHECK_EMBEDDING_CTX_LENGTH = True if env_value == "true" else False

# Only parse RAG_DISTANCE_THRESHOLD when it will actually be applied (pgvector).
# Under atlas-mongo the setting is documented as ignored, so parsing it
# unconditionally would turn a stale/non-numeric value into a hard boot failure
# for an unrelated backend.
RAG_DISTANCE_THRESHOLD = None
if VECTOR_DB_TYPE == VectorDBType.PGVECTOR:
    _distance_threshold_raw = get_env_variable("RAG_DISTANCE_THRESHOLD", None)
    if _distance_threshold_raw not in (None, ""):
        RAG_DISTANCE_THRESHOLD = float(_distance_threshold_raw)

## Embeddings


def init_embeddings(provider, model, dimensions=None):
    if provider == EmbeddingsProvider.OPENAI:
        from langchain_openai import OpenAIEmbeddings

        kwargs = dict(
            model=model,
            api_key=RAG_OPENAI_API_KEY,
            openai_api_base=RAG_OPENAI_BASEURL,
            openai_proxy=RAG_OPENAI_PROXY,
            chunk_size=EMBEDDINGS_CHUNK_SIZE,
            check_embedding_ctx_length=RAG_CHECK_EMBEDDING_CTX_LENGTH,
        )
        if dimensions is not None:
            kwargs["dimensions"] = dimensions
        return OpenAIEmbeddings(**kwargs)
    elif provider == EmbeddingsProvider.AZURE:
        from langchain_openai import AzureOpenAIEmbeddings

        kwargs = dict(
            azure_deployment=model,
            api_key=RAG_AZURE_OPENAI_API_KEY,
            azure_endpoint=RAG_AZURE_OPENAI_ENDPOINT,
            api_version=RAG_AZURE_OPENAI_API_VERSION,
            chunk_size=EMBEDDINGS_CHUNK_SIZE,
            check_embedding_ctx_length=RAG_CHECK_EMBEDDING_CTX_LENGTH,
        )
        if dimensions is not None:
            kwargs["dimensions"] = dimensions
        return AzureOpenAIEmbeddings(**kwargs)
    elif provider == EmbeddingsProvider.HUGGINGFACE:
        from langchain_huggingface import HuggingFaceEmbeddings

        return HuggingFaceEmbeddings(
            model_name=model, encode_kwargs={"normalize_embeddings": True}
        )
    elif provider == EmbeddingsProvider.HUGGINGFACETEI:
        from langchain_huggingface import HuggingFaceEndpointEmbeddings

        return HuggingFaceEndpointEmbeddings(model=model)
    elif provider == EmbeddingsProvider.OLLAMA:
        from langchain_ollama import OllamaEmbeddings

        return OllamaEmbeddings(model=model, base_url=OLLAMA_BASE_URL)
    elif provider == EmbeddingsProvider.GOOGLE_GENAI:
        from langchain_google_genai import GoogleGenerativeAIEmbeddings

        return GoogleGenerativeAIEmbeddings(
            model=model,
            google_api_key=RAG_GOOGLE_API_KEY or None,
        )
    elif provider == EmbeddingsProvider.GOOGLE_VERTEXAI:
        from langchain_google_genai import GoogleGenerativeAIEmbeddings

        return GoogleGenerativeAIEmbeddings(
            model=model,
            google_api_key=RAG_GOOGLE_API_KEY or None,
            vertexai=True,
            project=get_env_variable("GOOGLE_CLOUD_PROJECT", None),
            location=get_env_variable("GOOGLE_CLOUD_LOCATION", "us-central1"),
        )
    elif provider == EmbeddingsProvider.BEDROCK:
        from langchain_aws import BedrockEmbeddings

        session_kwargs = {
            "aws_access_key_id": AWS_ACCESS_KEY_ID,
            "aws_secret_access_key": AWS_SECRET_ACCESS_KEY,
            "region_name": AWS_DEFAULT_REGION,
        }

        if AWS_SESSION_TOKEN:
            session_kwargs["aws_session_token"] = AWS_SESSION_TOKEN

        session = boto3.Session(**session_kwargs)
        return BedrockEmbeddings(
            client=session.client("bedrock-runtime"),
            model_id=model,
            region_name=AWS_DEFAULT_REGION,
        )
    else:
        raise ValueError(f"Unsupported embeddings provider: {provider}")


EMBEDDINGS_PROVIDER = EmbeddingsProvider(
    get_env_variable("EMBEDDINGS_PROVIDER", EmbeddingsProvider.OPENAI.value).lower()
)

# Only parse EMBEDDINGS_DIMENSIONS for providers that honor it (OpenAI / Azure).
# Parsing unconditionally at import would turn an unrelated stale env var
# (e.g. EMBEDDINGS_DIMENSIONS=foo left over from an OpenAI deployment) into a
# hard boot failure under bedrock / hf / ollama / etc., even though those
# providers silently ignore the value.
EMBEDDINGS_DIMENSIONS = None

if EMBEDDINGS_PROVIDER in (EmbeddingsProvider.OPENAI, EmbeddingsProvider.AZURE):
    _embeddings_dimensions_raw = get_env_variable("EMBEDDINGS_DIMENSIONS", None)
    if _embeddings_dimensions_raw not in (None, ""):
        EMBEDDINGS_DIMENSIONS = int(_embeddings_dimensions_raw)

if EMBEDDINGS_PROVIDER == EmbeddingsProvider.OPENAI:
    EMBEDDINGS_MODEL = get_env_variable("EMBEDDINGS_MODEL", "text-embedding-3-small")
    # 1000 is the default chunk size for OpenAI, but this causes API rate limits to be hit
    EMBEDDINGS_CHUNK_SIZE = get_env_variable("EMBEDDINGS_CHUNK_SIZE", 200)
elif EMBEDDINGS_PROVIDER == EmbeddingsProvider.AZURE:
    EMBEDDINGS_MODEL = get_env_variable("EMBEDDINGS_MODEL", "text-embedding-3-small")
    # 2048 is the default (and maximum) chunk size for Azure, but this often causes unexpected 429 errors
    EMBEDDINGS_CHUNK_SIZE = get_env_variable("EMBEDDINGS_CHUNK_SIZE", 200)
elif EMBEDDINGS_PROVIDER == EmbeddingsProvider.HUGGINGFACE:
    EMBEDDINGS_MODEL = get_env_variable(
        "EMBEDDINGS_MODEL", "sentence-transformers/all-MiniLM-L6-v2"
    )
elif EMBEDDINGS_PROVIDER == EmbeddingsProvider.HUGGINGFACETEI:
    EMBEDDINGS_MODEL = get_env_variable(
        "EMBEDDINGS_MODEL", "http://huggingfacetei:3000"
    )
elif EMBEDDINGS_PROVIDER == EmbeddingsProvider.GOOGLE_VERTEXAI:
    EMBEDDINGS_MODEL = get_env_variable("EMBEDDINGS_MODEL", "gemini-embedding-001")
elif EMBEDDINGS_PROVIDER == EmbeddingsProvider.OLLAMA:
    EMBEDDINGS_MODEL = get_env_variable("EMBEDDINGS_MODEL", "nomic-embed-text")
elif EMBEDDINGS_PROVIDER == EmbeddingsProvider.GOOGLE_GENAI:
    EMBEDDINGS_MODEL = get_env_variable("EMBEDDINGS_MODEL", "gemini-embedding-001")
elif EMBEDDINGS_PROVIDER == EmbeddingsProvider.BEDROCK:
    EMBEDDINGS_MODEL = get_env_variable(
        "EMBEDDINGS_MODEL", "amazon.titan-embed-text-v1"
    )
    AWS_DEFAULT_REGION = get_env_variable("AWS_DEFAULT_REGION", "us-east-1")
else:
    raise ValueError(f"Unsupported embeddings provider: {EMBEDDINGS_PROVIDER}")

embeddings = init_embeddings(
    EMBEDDINGS_PROVIDER, EMBEDDINGS_MODEL, dimensions=EMBEDDINGS_DIMENSIONS
)

logger.info(f"Initialized embeddings of type: {type(embeddings)}")

# Vector store
if VECTOR_DB_TYPE == VectorDBType.PGVECTOR:
    vector_store = get_vector_store(
        connection_string=CONNECTION_STRING,
        embeddings=embeddings,
        collection_name=COLLECTION_NAME,
        mode="async",
        create_extension=PGVECTOR_CREATE_EXTENSION,
        pool_pre_ping=PG_POOL_PRE_PING,
        pool_recycle=PG_POOL_RECYCLE,
        schema=POSTGRES_SCHEMA,
    )
elif VECTOR_DB_TYPE == VectorDBType.ATLAS_MONGO:
    # Backward compatability check
    if MONGO_VECTOR_COLLECTION:
        logger.info(
            f"DEPRECATED: Please remove env var MONGO_VECTOR_COLLECTION and instead use COLLECTION_NAME and ATLAS_SEARCH_INDEX. You can set both as same, but not neccessary. See README for more information."
        )
        ATLAS_SEARCH_INDEX = MONGO_VECTOR_COLLECTION
        COLLECTION_NAME = MONGO_VECTOR_COLLECTION
    vector_store = get_vector_store(
        connection_string=ATLAS_MONGO_DB_URI,
        embeddings=embeddings,
        collection_name=COLLECTION_NAME,
        mode="atlas-mongo",
        search_index=ATLAS_SEARCH_INDEX,
    )
else:
    raise ValueError(f"Unsupported vector store type: {VECTOR_DB_TYPE}")

retriever = vector_store.as_retriever()

known_source_ext = [
    "go",
    "py",
    "java",
    "sh",
    "bat",
    "ps1",
    "cmd",
    "js",
    "ts",
    "css",
    "cpp",
    "hpp",
    "h",
    "c",
    "cs",
    "sql",
    "log",
    "ini",
    "pl",
    "pm",
    "r",
    "dart",
    "dockerfile",
    "env",
    "php",
    "hs",
    "hsc",
    "lua",
    "nginxconf",
    "conf",
    "m",
    "mm",
    "plsql",
    "perl",
    "rb",
    "rs",
    "db2",
    "scala",
    "bash",
    "swift",
    "vue",
    "svelte",
    "yml",
    "yaml",
    "eml",
    "ex",
    "exs",
    "erl",
    "tsx",
    "jsx",
    "lhs",
]
