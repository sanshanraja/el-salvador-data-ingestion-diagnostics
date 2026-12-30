import csv
import json
import logging
import random
import re
import subprocess
import time
from pathlib import Path
from typing import Any, Optional

import pandas as pd
import requests


# ============================================================
# SETTINGS
# ============================================================

# Exact API structure copied from the browser.
API_BASE = "https://apiconsulta.srs.gob.sv/public//productos"

# Keep this at 10 until the v2 retry behaviour is verified.
# After checking the output, change this to None for all 14,786 products.
TEST_LIMIT: Optional[int] = None

PAGE_SIZE = 25
REQUEST_DELAY = 1.0
MAX_RETRIES = 5
TIMEOUT = 60

# Because this is a PyCharm scratch file, __file__ may not work normally.
try:
    SCRIPT_FOLDER = Path(__file__).resolve().parent
except NameError:
    SCRIPT_FOLDER = Path.cwd()

OUTPUT_FOLDER = SCRIPT_FOLDER / "el_salvador_srs_output"
OUTPUT_FOLDER.mkdir(parents=True, exist_ok=True)

RUN_MODE = "test" if TEST_LIMIT is not None else "full"

CSV_FILE = OUTPUT_FOLDER / f"El_Salvador_SRS_{RUN_MODE}.csv"
EXCEL_FILE = OUTPUT_FOLDER / f"El_Salvador_SRS_{RUN_MODE}.xlsx"
CHECKPOINT_FILE = OUTPUT_FOLDER / f"El_Salvador_SRS_{RUN_MODE}_checkpoint_v2.json"
FAILED_FILE = OUTPUT_FOLDER / f"El_Salvador_SRS_{RUN_MODE}_failed_v2.tsv"

NO_REGULATED_PRICE_MESSAGE = (
    "This CHM does not have a regulated price in the most recent listing."
)

NO_CHM_MESSAGE = (
    "This medicine does not belong to any Homogeneous Group of Medicines (CHM)"
)

CHM_PRESENT_MESSAGE = "Homogeneous Group of Medicines (CHM)"


# ============================================================
# LOGGING
# ============================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    datefmt="%H:%M:%S",
)

logger = logging.getLogger("ElSalvadorSRS")


# ============================================================
# BROWSER HEADERS
# ============================================================

HEADERS = {
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "en-US,en;q=0.9,en-IN;q=0.8",
    "Cache-Control": "no-cache",
    "Origin": "https://info.srs.gob.sv",
    "Pragma": "no-cache",
    "Priority": "u=1, i",
    "Referer": "https://info.srs.gob.sv/",
    "Sec-CH-UA": (
        '"Not=A?Brand";v="99", '
        '"Microsoft Edge";v="151", '
        '"Chromium";v="151"'
    ),
    "Sec-CH-UA-Mobile": "?0",
    "Sec-CH-UA-Platform": '"Windows"',
    "Sec-Fetch-Dest": "empty",
    "Sec-Fetch-Mode": "cors",
    "Sec-Fetch-Site": "same-site",
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/151.0.0.0 Safari/537.36 Edg/151.0.0.0"
    ),
}


# Session must be created BEFORE session.headers.update().
session = requests.Session()
session.headers.update(HEADERS)


# ============================================================
# GENERAL HELPERS
# ============================================================

def clean_text(value: Any) -> str:
    """Convert a value into clean single-line text."""

    if value is None:
        return ""

    if isinstance(value, bool):
        return "True" if value else "False"

    if isinstance(value, (int, float)):
        return str(value)

    if isinstance(value, str):
        value = re.sub(r"<[^>]+>", " ", value)
        value = value.replace("\xa0", " ")
        value = re.sub(r"\s+", " ", value)
        return value.strip()

    if isinstance(value, list):
        values = [clean_text(item) for item in value]
        return "; ".join(item for item in values if item)

    if isinstance(value, dict):
        preferred_keys = (
            "nombre",
            "nombrevia",
            "nombreforma",
            "nombrepropietario",
            "nombrelaboratorio",
            "descripcion",
            "principio_activo",
            "concentracion",
            "valor",
        )

        for key in preferred_keys:
            if key in value and value[key] not in (None, "", [], {}):
                return clean_text(value[key])

        values = [clean_text(item) for item in value.values()]
        return "; ".join(item for item in values if item)

    return clean_text(str(value))


def first_value(data: Any, *keys: str, default: Any = "") -> Any:
    """Find the first non-empty value matching one of the supplied keys."""

    if not isinstance(data, dict):
        return default

    lowered = {str(key).lower(): key for key in data.keys()}

    for requested_key in keys:
        real_key = lowered.get(requested_key.lower())

        if real_key is not None:
            value = data.get(real_key)

            if value not in (None, "", [], {}):
                return value

    return default


def recursive_find(data: Any, candidate_keys: tuple[str, ...]) -> Any:
    """Recursively find a value using several possible API key names."""

    wanted = {key.lower() for key in candidate_keys}

    if isinstance(data, dict):
        for key, value in data.items():
            if str(key).lower() in wanted:
                if value not in (None, "", [], {}):
                    return value

        for value in data.values():
            found = recursive_find(value, candidate_keys)

            if found not in (None, "", [], {}):
                return found

    elif isinstance(data, list):
        for item in data:
            found = recursive_find(item, candidate_keys)

            if found not in (None, "", [], {}):
                return found

    return ""


def unwrap_api_data(payload: Any) -> Any:
    """Return the useful content inside an API response."""

    if payload is None:
        return None

    if isinstance(payload, dict):
        if "data" in payload:
            return payload["data"]

        return payload

    return payload


def normalize_product_list(payload: Any) -> list[dict[str, Any]]:
    """Extract the product array from the paginated response."""

    data = unwrap_api_data(payload)

    if isinstance(data, list):
        return [item for item in data if isinstance(item, dict)]

    if isinstance(data, dict):
        for key in (
            "data",
            "items",
            "productos",
            "results",
            "resultados",
            "records",
        ):
            value = data.get(key)

            if isinstance(value, list):
                return [item for item in value if isinstance(item, dict)]

    return []


def get_total(payload: Any) -> int:
    """Read total record count from the product-list response."""

    candidates = []

    if isinstance(payload, dict):
        candidates.append(payload)

        if isinstance(payload.get("data"), dict):
            candidates.append(payload["data"])

    for data in candidates:
        for key in ("total", "total_items", "totalItems", "count"):
            value = data.get(key)

            try:
                if value is not None:
                    return int(value)
            except (TypeError, ValueError):
                pass

    return 0


# ============================================================
# REQUEST HANDLING
# ============================================================

def curl_json(
    url: str,
    params: Optional[dict[str, Any]] = None,
) -> Any:
    """
    Download JSON using Windows curl.exe.

    This closely follows the successful browser Copy-as-cURL request and
    avoids the 522 response seen with Python requests.
    """

    command = [
        "curl.exe",
        "--silent",
        "--show-error",
        "--location",
        "--compressed",
        "--max-time",
        str(TIMEOUT),
        "--url",
        url,
    ]

    if params:
        for key, value in params.items():
            command.extend(
                [
                    "--get",
                    "--data-urlencode",
                    f"{key}={value}",
                ]
            )

    for header_name, header_value in HEADERS.items():
        command.extend(
            [
                "-H",
                f"{header_name}: {header_value}",
            ]
        )

    completed = subprocess.run(
        command,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        check=False,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )

    if completed.returncode != 0:
        raise RuntimeError(
            f"curl.exe returned code {completed.returncode}: "
            f"{completed.stderr.strip()}"
        )

    response_text = completed.stdout.strip()

    if not response_text:
        raise RuntimeError("The server returned an empty response.")

    if response_text.startswith("<!DOCTYPE") or response_text.startswith("<html"):
        raise RuntimeError(
            "The server returned HTML instead of JSON: "
            f"{response_text[:200]}"
        )

    try:
        return json.loads(response_text)
    except json.JSONDecodeError as error:
        raise RuntimeError(
            "Could not decode server response as JSON. "
            f"Response begins with: {response_text[:300]}"
        ) from error


def requests_json(
    url: str,
    params: Optional[dict[str, Any]] = None,
) -> Any:
    """Fallback request using the requests package."""

    response = session.get(
        url,
        params=params,
        timeout=TIMEOUT,
        allow_redirects=True,
    )

    response.raise_for_status()

    content_type = response.headers.get("Content-Type", "").lower()

    if "json" not in content_type:
        text = response.text.strip()

        if text.startswith("<!DOCTYPE") or text.startswith("<html"):
            raise RuntimeError(
                f"HTML returned instead of JSON from {response.url}"
            )

    return response.json()


def get_json(
    url: str,
    params: Optional[dict[str, Any]] = None,
    allow_failure: bool = False,
) -> Any:
    """
    Request JSON with retries and a real two-transport fallback.

    Per attempt:
      1. Try curl.exe first.
      2. If curl fails for ANY reason (including curl code 18),
         immediately try Python requests.
      3. Only if BOTH transports fail do we wait and retry.

    This is useful for SRS endpoints that intermittently terminate
    curl transfers before the full response body is received.
    """

    last_error: Optional[Exception] = None

    for attempt in range(1, MAX_RETRIES + 1):
        curl_error: Optional[Exception] = None
        requests_error: Optional[Exception] = None

        # --------------------------------------------------------
        # Transport 1: curl.exe
        # --------------------------------------------------------
        try:
            payload = curl_json(url, params)
            return payload

        except Exception as error:
            curl_error = error

            logger.warning(
                "curl failed | attempt %s/%s | trying requests fallback | "
                "%s | %s",
                attempt,
                MAX_RETRIES,
                url,
                error,
            )

        # --------------------------------------------------------
        # Transport 2: Python requests
        # --------------------------------------------------------
        try:
            payload = requests_json(url, params)

            logger.info(
                "requests fallback succeeded | attempt %s/%s | %s",
                attempt,
                MAX_RETRIES,
                url,
            )

            return payload

        except (
            requests.Timeout,
            requests.ConnectionError,
            requests.HTTPError,
            json.JSONDecodeError,
            RuntimeError,
            ValueError,
            Exception,
        ) as error:
            requests_error = error

        # Both transports failed on this attempt.
        combined_message = (
            f"curl failed: {curl_error} | "
            f"requests failed: {requests_error}"
        )
        last_error = RuntimeError(combined_message)

        wait_time = min(60.0, 2 ** (attempt - 1))
        wait_time += random.uniform(0.5, 1.5)

        logger.warning(
            "Both transports failed | retry %s/%s in %.1fs | %s | %s",
            attempt,
            MAX_RETRIES,
            wait_time,
            url,
            combined_message,
        )

        if attempt < MAX_RETRIES:
            time.sleep(wait_time)

    if allow_failure:
        logger.error(
            "Request failed after %s attempts using curl + requests | %s",
            MAX_RETRIES,
            url,
        )
        return None

    raise RuntimeError(
        f"Request failed after {MAX_RETRIES} attempts using "
        f"curl + requests: {url} | {last_error}"
    )


# ============================================================
# CHECKPOINT AND FAILURE HANDLING
# ============================================================

def load_checkpoint() -> dict[str, Any]:
    if not CHECKPOINT_FILE.exists():
        return {"completed": [], "rows": []}

    try:
        with CHECKPOINT_FILE.open("r", encoding="utf-8") as file:
            payload = json.load(file)

        if not isinstance(payload, dict):
            return {"completed": [], "rows": []}

        payload.setdefault("completed", [])
        payload.setdefault("rows", [])

        return payload

    except Exception as error:
        logger.warning("Could not read checkpoint: %s", error)
        return {"completed": [], "rows": []}


def save_checkpoint(
    completed: set[str],
    rows: list[dict[str, Any]],
) -> None:
    temporary_file = CHECKPOINT_FILE.with_suffix(".tmp")

    payload = {
        "completed": sorted(completed),
        "rows": rows,
    }

    with temporary_file.open("w", encoding="utf-8") as file:
        json.dump(
            payload,
            file,
            ensure_ascii=False,
            indent=2,
        )

    temporary_file.replace(CHECKPOINT_FILE)


def save_failed(
    product_id: str,
    reason: str,
    section: str = "PRODUCT",
) -> None:
    """Append a failed product/section to a tab-separated retry log."""
    file_exists = FAILED_FILE.exists()

    with FAILED_FILE.open("a", encoding="utf-8") as file:
        if not file_exists:
            file.write("product_id\tsection\treason\n")

        clean_reason = clean_text(reason).replace("\t", " ")
        file.write(f"{product_id}\t{section}\t{clean_reason}\n")


# ============================================================
# PRODUCT-LIST EXTRACTION
# ============================================================

def product_list_params(page: int) -> dict[str, Any]:
    return {
        "page": page,
        "page-max": PAGE_SIZE,
        "q": "%",
    }


def get_products() -> tuple[list[dict[str, Any]], int]:
    """
    Download products until TEST_LIMIT or the full reported total is reached.

    Important:
    The SRS API may return fewer records than PAGE_SIZE on a page
    (for example 15 even when page-max=25). Therefore we must NOT
    assume a short page means the dataset has ended.
    """

    products: list[dict[str, Any]] = []
    seen_ids: set[str] = set()
    page = 1
    reported_total = 0

    while True:
        logger.info("Downloading product-list page %s", page)

        payload = get_json(
            API_BASE,
            params=product_list_params(page),
        )

        if reported_total == 0:
            reported_total = get_total(payload)

            if reported_total:
                logger.info(
                    "Website reports %s main products",
                    reported_total,
                )

        page_products = normalize_product_list(payload)

        if not page_products:
            logger.info("No products returned on page %s", page)
            break

        new_on_page = 0

        for product in page_products:
            product_id = clean_text(
                first_value(
                    product,
                    "id",
                    "registro",
                    "nroregistro",
                    "numero_registro",
                )
            )

            # If an ID is unavailable, keep the row using a page/index marker
            # rather than silently dropping it.
            marker = product_id or json.dumps(
                product,
                sort_keys=True,
                ensure_ascii=False,
                default=str,
            )

            if marker in seen_ids:
                continue

            seen_ids.add(marker)
            products.append(product)
            new_on_page += 1

            if TEST_LIMIT is not None and len(products) >= TEST_LIMIT:
                products = products[:TEST_LIMIT]
                logger.info(
                    "Product list collected: %s%s",
                    len(products),
                    f"/{reported_total}" if reported_total else "",
                )
                return products, reported_total

        logger.info(
            "Product list collected: %s%s | page %s returned %s, new %s",
            len(products),
            f"/{reported_total}" if reported_total else "",
            page,
            len(page_products),
            new_on_page,
        )

        if reported_total and len(products) >= reported_total:
            break

        # Safety stop: if the API repeats exactly the same page forever,
        # do not loop endlessly.
        if new_on_page == 0:
            logger.warning(
                "Page %s returned no new products; stopping pagination "
                "to avoid an infinite loop.",
                page,
            )
            break

        page += 1
        time.sleep(REQUEST_DELAY)

    return products, reported_total


# ============================================================
# DETAIL ENDPOINTS
# ============================================================

def detail_url(product_id: str, section: str) -> str:
    # Exact observed structure:
    # /public//productos/{registration-number}/reg
    # /public//productos/{registration-number}/chm
    # /public//productos/{registration-number}/precios
    return f"{API_BASE}/{product_id}/{section}"


def fetch_product_section(
    product_id: str,
    section: str,
) -> tuple[Any, bool, str]:
    """
    Fetch one detail endpoint and explicitly report transport success.

    Important:
    - HTTP/API success with empty/null JSON => success=True.
    - curl/HTTP/timeout/JSON failure after retries => success=False.
    """
    url = detail_url(product_id, section)

    try:
        payload = get_json(
            url,
            allow_failure=False,
        )
        return unwrap_api_data(payload), True, ""

    except Exception as error:
        logger.error(
            "Section failed | %s | %s | %s",
            product_id,
            section,
            error,
        )
        return None, False, str(error)


def get_product_sections(
    product_id: str,
) -> tuple[Any, Any, Any, dict[str, bool], dict[str, str]]:
    reg_data, reg_ok, reg_error = fetch_product_section(
        product_id,
        "reg",
    )

    time.sleep(REQUEST_DELAY)

    chm_data, chm_ok, chm_error = fetch_product_section(
        product_id,
        "chm",
    )

    time.sleep(REQUEST_DELAY)

    price_data, price_ok, price_error = fetch_product_section(
        product_id,
        "precios",
    )

    statuses = {
        "reg": reg_ok,
        "chm": chm_ok,
        "precios": price_ok,
    }

    errors = {
        "reg": reg_error,
        "chm": chm_error,
        "precios": price_error,
    }

    return reg_data, chm_data, price_data, statuses, errors


# ============================================================
# REGISTRATION INFORMATION
# ============================================================

def parse_manufacturers(registration: Any) -> str:
    value = recursive_find(
        registration,
        (
            "fabricantes",
            "fabricante",
            "manufacturers",
            "manufacturer",
            "laboratorios",
            "laboratorio",
        ),
    )

    if not value:
        return ""

    if isinstance(value, list):
        results = []

        for item in value:
            if isinstance(item, dict):
                manufacturer_name = first_value(
                    item,
                    "nombre",
                    "nombrelaboratorio",
                    "laboratorio",
                    "fabricante",
                    "name",
                )

                manufacturer_type = first_value(
                    item,
                    "tipo",
                    "tipo_fabricante",
                    "tipoFabricante",
                    "rol",
                )

                text = clean_text(manufacturer_name)

                if manufacturer_type:
                    text = f"{text} ({clean_text(manufacturer_type)})"

                if text:
                    results.append(text)

            else:
                text = clean_text(item)

                if text:
                    results.append(text)

        return "; ".join(results)

    return clean_text(value)


def parse_formulation(
    registration: Any,
) -> tuple[str, str]:
    active_ingredients: list[str] = []
    concentrations: list[str] = []

    formula = recursive_find(
        registration,
        (
            "formula",
            "formulacion",
            "formulación",
            "principiosActivos",
            "principios_activos",
        ),
    )

    formula_items: list[Any]

    if isinstance(formula, list):
        formula_items = formula
    elif isinstance(formula, dict):
        formula_items = [formula]
    else:
        formula_items = []

    for item in formula_items:
        if not isinstance(item, dict):
            continue

        ingredient = first_value(
            item,
            "principio_activo",
            "principioActivo",
            "nombreprincipio",
            "nombre",
            "ingrediente",
            "active_ingredient",
        )

        concentration = first_value(
            item,
            "concentracion",
            "concentración",
            "concentration",
            "cantidad",
            "valor",
        )

        if ingredient:
            active_ingredients.append(clean_text(ingredient))

        if concentration:
            concentrations.append(clean_text(concentration))

    if not active_ingredients:
        ingredient = recursive_find(
            registration,
            (
                "principio_activo",
                "principioActivo",
                "nombreprincipio",
                "ingrediente_activo",
                "active_ingredient",
            ),
        )

        if ingredient:
            active_ingredients.append(clean_text(ingredient))

    if not concentrations:
        concentration = recursive_find(
            registration,
            (
                "concentracion",
                "concentración",
                "concentration",
            ),
        )

        if concentration:
            concentrations.append(clean_text(concentration))

    return (
        "; ".join(value for value in active_ingredients if value),
        "; ".join(value for value in concentrations if value),
    )


def parse_registration(
    product: dict[str, Any],
    registration: Any,
) -> dict[str, str]:
    source = registration if isinstance(registration, dict) else {}

    product_id = clean_text(
        first_value(
            product,
            "id",
            "registro",
            "nroregistro",
            "numero_registro",
        )
    )

    health_registration = clean_text(
        first_value(
            source,
            "id",
            "registro",
            "nroregistro",
            "numero_registro",
            "numeroRegistro",
            default=product_id,
        )
    )

    product_name = clean_text(
        first_value(
            source,
            "nombreComercial",
            "nombrecomercial",
            "nombre_comercial",
            "nombre",
            default=first_value(
                product,
                "nombreComercial",
                "nombrecomercial",
                "nombre_comercial",
                "nombre",
            ),
        )
    )

    administrative_channel = clean_text(
        recursive_find(
            source,
            (
                "nombrevia",
                "viaAdministracion",
                "via_administracion",
                "vía_administración",
                "administrative_channel",
            ),
        )
    )

    pharmaceutical_form = clean_text(
        recursive_find(
            source,
            (
                "nombreforma",
                "formaFarmaceutica",
                "forma_farmaceutica",
                "forma_farmacéutica",
                "pharmaceutical_form",
            ),
        )
    )

    holder = clean_text(
        recursive_find(
            source,
            (
                "nombrepropietario",
                "propietario",
                "titular",
                "holder",
            ),
        )
    )

    manufacturers = parse_manufacturers(source)

    active_ingredient, concentration = parse_formulation(source)

    therapeutic_indications = clean_text(
        recursive_find(
            source,
            (
                "indicaciones",
                "indicacionesTerapeuticas",
                "indicaciones_terapeuticas",
                "indicaciones_terapéuticas",
                "therapeutic_indications",
            ),
        )
    )

    return {
        "Product Name": product_name,
        "Health Registration Number": health_registration,
        "Administrative Channel": administrative_channel,
        "Pharmaceutical Form": pharmaceutical_form,
        "Holder": holder,
        "Manufacturers": manufacturers,
        "Active Ingredient": active_ingredient,
        "Concentration": concentration,
        "Therapeutic Indications": therapeutic_indications,
    }


# ============================================================
# CHM AND PRICE INFORMATION
# ============================================================

def has_useful_data(value: Any) -> bool:
    if value in (None, "", [], {}):
        return False

    if isinstance(value, dict):
        meaningful_values = [
            item
            for key, item in value.items()
            if str(key).lower() not in {"status", "success"}
        ]

        return any(has_useful_data(item) for item in meaningful_values)

    if isinstance(value, list):
        return any(has_useful_data(item) for item in value)

    return True


def chm_comment(chm_data: Any) -> str:
    if has_useful_data(chm_data):
        return CHM_PRESENT_MESSAGE

    return NO_CHM_MESSAGE


def locate_presentations(data: Any) -> list[dict[str, Any]]:
    """Recursively locate presentation/price records."""

    results: list[dict[str, Any]] = []

    if isinstance(data, dict):
        keys_lower = {str(key).lower() for key in data.keys()}

        looks_like_presentation = bool(
            keys_lower.intersection(
                {
                    "descripcion",
                    "descripcion_cp",
                    "presentacion",
                    "presentación",
                    "pvmp",
                    "precio",
                    "precio_unitario",
                    "precio_presentacion",
                    "precio_presentacion_max",
                    "precio_presentacion_min",
                    "cp",
                    "n_registro",
                }
            )
        )

        if looks_like_presentation:
            results.append(data)

        for value in data.values():
            results.extend(locate_presentations(value))

    elif isinstance(data, list):
        for item in data:
            results.extend(locate_presentations(item))

    unique_results: list[dict[str, Any]] = []
    seen: set[str] = set()

    for item in results:
        marker = json.dumps(
            item,
            sort_keys=True,
            ensure_ascii=False,
            default=str,
        )

        if marker not in seen:
            seen.add(marker)
            unique_results.append(item)

    return unique_results


def parse_presentation(item: dict[str, Any]) -> str:
    value = first_value(
        item,
        "descripcion",
        "descripcion_cp",
        "descripcionCP",
        "presentacion",
        "presentación",
        "nombre",
        "cp",
    )

    return clean_text(value)


def parse_price(item: dict[str, Any]) -> str:
    value = first_value(
        item,
        "pvmp",
        "PVMP",
        "precio_unitario",
        "precioUnitario",
        "precio",
        "valor",
        "precio_presentacion",
        "precio_presentacion_max",
        "max",
        "precio_max",
    )

    if value in (None, ""):
        price_range = first_value(
            item,
            "rango_precios",
            "rangoPrecios",
            "precios_rango",
        )

        if price_range:
            value = price_range

    text = clean_text(value)

    if not text:
        return ""

    if text.startswith("$"):
        return text

    try:
        numeric = float(text.replace(",", ""))

        if numeric.is_integer():
            return f"$ {int(numeric)}"

        return f"$ {numeric:.4f}".rstrip("0").rstrip(".")

    except ValueError:
        return text


def build_product_rows(
    product: dict[str, Any],
    reg_data: Any,
    chm_data: Any,
    price_data: Any,
) -> list[dict[str, str]]:
    registration = parse_registration(product, reg_data)
    comment = chm_comment(chm_data)

    presentations = locate_presentations(price_data)

    priced_presentations = []

    for item in presentations:
        presentation = parse_presentation(item)
        price = parse_price(item)

        if presentation or price:
            priced_presentations.append(
                {
                    "presentation": presentation,
                    "price": price,
                }
            )

    if not priced_presentations:
        row = dict(registration)
        row["Maximum Prices Comment"] = comment
        row["Presentations (Medical samples included)"] = ""
        row["PVMP Unitary"] = NO_REGULATED_PRICE_MESSAGE
        return [row]

    rows: list[dict[str, str]] = []

    for presentation in priced_presentations:
        row = dict(registration)
        row["Maximum Prices Comment"] = comment
        row["Presentations (Medical samples included)"] = presentation[
            "presentation"
        ]
        row["PVMP Unitary"] = (
            presentation["price"]
            if presentation["price"]
            else NO_REGULATED_PRICE_MESSAGE
        )
        rows.append(row)

    return rows


# ============================================================
# EXPORT
# ============================================================

COLUMN_ORDER = [
    "Product Name",
    "Health Registration Number",
    "Maximum Prices Comment",
    "Administrative Channel",
    "Pharmaceutical Form",
    "Holder",
    "Manufacturers",
    "Active Ingredient",
    "Concentration",
    "Therapeutic Indications",
    "Presentations (Medical samples included)",
    "PVMP Unitary",
]


def export_csv(rows: list[dict[str, Any]]) -> None:
    temporary_file = CSV_FILE.with_suffix(".tmp")

    with temporary_file.open(
        "w",
        newline="",
        encoding="utf-8-sig",
    ) as file:
        writer = csv.DictWriter(
            file,
            fieldnames=COLUMN_ORDER,
            extrasaction="ignore",
        )

        writer.writeheader()

        for row in rows:
            writer.writerow(
                {
                    column: clean_text(row.get(column, ""))
                    for column in COLUMN_ORDER
                }
            )

    temporary_file.replace(CSV_FILE)


def export_excel(rows: list[dict[str, Any]]) -> None:
    dataframe = pd.DataFrame(rows)

    for column in COLUMN_ORDER:
        if column not in dataframe.columns:
            dataframe[column] = ""

    dataframe = dataframe[COLUMN_ORDER]
    dataframe = dataframe.fillna("")

    temporary_file = EXCEL_FILE.with_name(
        f"{EXCEL_FILE.stem}_temporary.xlsx"
    )

    with pd.ExcelWriter(
        temporary_file,
        engine="openpyxl",
    ) as writer:
        dataframe.to_excel(
            writer,
            sheet_name="SRS Data",
            index=False,
        )

        worksheet = writer.book["SRS Data"]
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions

        widths = {
            "A": 55,
            "B": 24,
            "C": 65,
            "D": 28,
            "E": 28,
            "F": 45,
            "G": 55,
            "H": 45,
            "I": 28,
            "J": 70,
            "K": 80,
            "L": 45,
        }

        for column_letter, width in widths.items():
            worksheet.column_dimensions[column_letter].width = width

        for row in worksheet.iter_rows():
            for cell in row:
                cell.alignment = cell.alignment.copy(
                    vertical="top",
                    wrap_text=True,
                )

    temporary_file.replace(EXCEL_FILE)


# ============================================================
# MAIN
# ============================================================

def main() -> None:
    logger.info("El Salvador SRS scraper v4 started")
    logger.info("Mode: %s", RUN_MODE)
    logger.info("API URL: %s", API_BASE)

    checkpoint = load_checkpoint()

    completed: set[str] = {
        str(value) for value in checkpoint.get("completed", [])
    }

    rows: list[dict[str, Any]] = checkpoint.get("rows", [])

    products, reported_total = get_products()

    logger.info(
        "Processing %s products%s",
        len(products),
        f" from website total {reported_total}" if reported_total else "",
    )

    for position, product in enumerate(products, start=1):
        product_id = clean_text(
            first_value(
                product,
                "id",
                "registro",
                "nroregistro",
                "numero_registro",
            )
        )

        product_name = clean_text(
            first_value(
                product,
                "nombreComercial",
                "nombrecomercial",
                "nombre_comercial",
                "nombre",
            )
        )

        if not product_id:
            logger.error(
                "Missing product ID at position %s: %s",
                position,
                product,
            )
            save_failed(
                f"position-{position}",
                "Missing product ID",
            )
            continue

        if product_id in completed:
            logger.info(
                "Already completed %s/%s | %s",
                position,
                len(products),
                product_id,
            )
            continue

        try:
            (
                reg_data,
                chm_data,
                price_data,
                section_status,
                section_errors,
            ) = get_product_sections(product_id)

            product_rows = build_product_rows(
                product,
                reg_data,
                chm_data,
                price_data,
            )

            # If this product was saved partially in an earlier run, replace
            # those rows rather than duplicating them when retrying.
            rows = [
                row
                for row in rows
                if clean_text(
                    row.get("Health Registration Number", "")
                ) != product_id
            ]

            rows.extend(product_rows)

            failed_sections = [
                section
                for section, ok in section_status.items()
                if not ok
            ]

            if failed_sections:
                # IMPORTANT: keep the partial rows, but DO NOT mark the
                # product completed. A later run will retry it and replace
                # these rows if the missing endpoint recovers.
                completed.discard(product_id)

                for section in failed_sections:
                    save_failed(
                        product_id,
                        section_errors.get(section, "Unknown request failure"),
                        section=section,
                    )

                logger.warning(
                    "Saved PARTIAL %s/%s | %s | %s | failed sections: %s | "
                    "will retry on next run | output rows: %s",
                    position,
                    len(products),
                    product_id,
                    product_name,
                    ", ".join(failed_sections),
                    len(rows),
                )

            else:
                completed.add(product_id)

                logger.info(
                    "Saved COMPLETE %s/%s | %s | %s | output rows: %s",
                    position,
                    len(products),
                    product_id,
                    product_name,
                    len(rows),
                )

            save_checkpoint(completed, rows)
            export_csv(rows)

        except Exception as error:
            logger.exception(
                "Product failed %s/%s | %s | %s",
                position,
                len(products),
                product_id,
                error,
            )

            save_failed(product_id, str(error))

        time.sleep(REQUEST_DELAY)

    logger.info("Creating final CSV and Excel files")

    export_csv(rows)
    export_excel(rows)

    logger.info("Finished")
    logger.info("Products fully completed: %s", len(completed))
    logger.info(
        "Products pending retry: %s",
        max(0, len(products) - len(completed)),
    )
    logger.info("Output rows: %s", len(rows))
    logger.info("CSV: %s", CSV_FILE)
    logger.info("Excel: %s", EXCEL_FILE)
    logger.info("Failures: %s", FAILED_FILE)


if __name__ == "__main__":
    main()