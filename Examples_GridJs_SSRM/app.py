# app.py
# -------------------------------------------------------------
# Flask application that hosts Aspose.Cells GridJs services with the
# Server-Side Row Model (SSRM) enabled.
#
# A gridjs-spreadsheet client can only use SSRM when
#   1. GridJsOptions.ssrm.block_row_size >= SsrmOptions.MIN_BLOCK_ROW_SIZE (200), and
#   2. the workbook is served through GridJsService.detail_stream_json_with_uid,
#      because that streaming envelope is the only writer that emits the
#      "ssrm": true sheet flags, the root uniqueid and the first row block.
#
# Unlike the .NET package, aspose-cells-gridjs-net-python ships no controller
# base class (GridJsControllerBase is gone in 26.12), so every SSRM route below
# is written by hand on top of the service methods.
# -------------------------------------------------------------

from flask import (
    Flask,
    render_template,
    request,
    jsonify,
    Response,
    send_file,
    send_from_directory,
    abort,
)
import atexit
import io
import mimetypes
import os

# Aspose.Cells GridJs imports
from aspose.cellsgridjs import Config, GridJsOptions, GridJsService, SsrmEngine

BASE_DIRECTORY = os.path.dirname(os.path.abspath(__file__))
app = Flask(__name__)


def resolve_path(value: str) -> str:
    if os.path.isabs(value):
        return value
    return os.path.join(BASE_DIRECTORY, value)


# The sample workbook is committed under static/files, so the demo needs no setup step.
WORKBOOK_DIRECTORY = resolve_path(os.environ.get("GRIDJS_WORKBOOK_DIR", "static/files"))
DEFAULT_WORKBOOK = os.environ.get("GRIDJS_WORKBOOK", "ssrm-drawings-assets.xlsx")
SAMPLE_ROWS = 45000               # data rows on the BigSSRM sheet
CACHE_DIRECTORY = resolve_path(os.environ.get("GRIDJS_CACHE_DIR", "cache"))

# -------------------------------------------------------------
# GridJs service initialization
# -------------------------------------------------------------
options = GridJsOptions()
options.file_cache_directory = CACHE_DIRECTORY     # Cache folder (must exist)
options.base_route_name = "/GridJs"                # Base route used by the client

# -------------------------------------------------------------
# SSRM switch. block_row_size is the rows served per block and at the same time
# the activation threshold: SsrmOptions.MIN_BLOCK_ROW_SIZE is 200, so a smaller
# value is ignored and every sheet keeps the regular whole-sheet path.
# GridJsService copies these options into Config.ssrm when it is constructed,
# so they must be set before the service is created.
# -------------------------------------------------------------
SSRM_BLOCK_ROW_SIZE = 200
options.ssrm.block_row_size = SSRM_BLOCK_ROW_SIZE

# Ensure cache folder exists
os.makedirs(options.file_cache_directory, exist_ok=True)


def load_cells_license() -> None:
    """Apply the Aspose.Cells license to both wrapper modules, when present.

    The license is never committed: point ASPOSE_LICENSE_PATH at a copy that stays outside
    the repository, drop any *.lic file next to the project, or mount one at /app/license in
    a container. Aspose license file names are arbitrary, only the .lic extension is fixed,
    so the project lookup takes every *.lic it finds, alphabetically first one winning.
    Without a license Aspose.Cells inserts an extra *Evaluation Warning* sheet, and that
    sheet becomes the selected tab, so the workbook the browser opens is no longer the one
    this demo describes.
    """
    override = os.environ.get("ASPOSE_LICENSE_PATH", "")
    local = sorted(
        os.path.join(BASE_DIRECTORY, entry.name)
        for entry in os.scandir(BASE_DIRECTORY)
        if entry.is_file() and entry.name.lower().endswith(".lic")
    )
    for candidate in (override, "/app/license", *local):
        if not candidate or not os.path.exists(candidate):
            continue
        Config.set_license(candidate)
        try:
            from aspose.cells import License

            License().set_license(candidate)
        except ImportError:
            # The GridJs wrapper is already licensed; the pure Python one may not ship License.
            pass
        print("Aspose.Cells license set from " + candidate)
        return
    print("No Aspose.Cells license found; running in evaluation mode.")


load_cells_license()

print(
    "SSRM sample workbook "
    + os.path.join(WORKBOOK_DIRECTORY, DEFAULT_WORKBOOK)
    + " (block row size " + str(options.ssrm.block_row_size) + ")"
)

gridjs_service = GridJsService(options)

# -------------------------------------------------------------
# SSRM builds blocks on a background worker per open workbook and keeps it alive
# for a while. Shutting the engine down when the process exits releases those
# workers and their temporary block files immediately.
# -------------------------------------------------------------
def shutdown_ssrm() -> None:
    try:
        SsrmEngine.get_or_create().shutdown()
    except Exception:  # noqa: BLE001 - nothing useful to do on interpreter teardown
        pass


atexit.register(shutdown_ssrm)

# -------------------------------------------------------------
# Helper: Guess MIME type from a filename
# -------------------------------------------------------------
def guess_mime_type_from_filename(filename: str) -> str:
    mime_type, _ = mimetypes.guess_type(filename)
    return mime_type or "application/octet-stream"


def ssrm_enabled() -> bool:
    """SSRM is only active when the configured block size reaches the threshold."""
    return SsrmEngine.is_enabled()


# -------------------------------------------------------------
# Root routes
# -------------------------------------------------------------
@app.route("/")
def index():
    return render_template(
        "frameworks.html",
        block_row_size=options.ssrm.block_row_size,
        min_block_row_size=options.ssrm.MIN_BLOCK_ROW_SIZE,
        ssrm_enabled=ssrm_enabled(),
        workbook_name=DEFAULT_WORKBOOK,
        data_rows=SAMPLE_ROWS,
    )


@app.route("/spreadsheet")
def spreadsheet():
    """The server-template client page: no npm build required."""
    return render_template(
        "index.html",
        workbook_name=DEFAULT_WORKBOOK,
        block_row_size=options.ssrm.block_row_size,
    )


@app.route("/health")
def health():
    return Response(
        "Healthy" if ssrm_enabled() else "Healthy (SSRM inactive)",
        content_type="text/plain; charset=utf-8",
    )


@app.route("/content/img/<filename>")
@app.route("/image/<filename>")
def gridjs_status_image(filename):
    # The only indicator the pinned CDN build asks for once loadingGif is set in
    # the client options.
    if filename != "loading.gif":
        abort(404)
    return send_from_directory(
        os.path.join(app.static_folder, "content", "img"),
        filename,
    )


# -------------------------------------------------------------
# 1️⃣ Load spreadsheet JSON — the SSRM envelope
# -------------------------------------------------------------
@app.route("/GridJs/LoadSpreadsheet", methods=["GET"])
def load_spreadsheet():
    uid = request.args.get("uid", "")
    filename = request.args.get("filename", DEFAULT_WORKBOOK)
    if not uid:
        return jsonify({"error": "uid is required"}), 400
    if filename != os.path.basename(filename):
        return jsonify({"error": "invalid filename"}), 400
    workbook_path = os.path.join(WORKBOOK_DIRECTORY, filename)
    if not os.path.exists(workbook_path):
        return jsonify({"error": "workbook not found"}), 404

    # The envelope writer is the only path that emits the ssrm flags, the root
    # uniqueid and the first row block, so the JSON goes to a stream.
    buffer = io.BytesIO()
    gridjs_service.detail_stream_json_with_uid(buffer, workbook_path, uid)
    buffer.seek(0)
    return Response(buffer.read(), mimetype="application/json")


# -------------------------------------------------------------
# SSRM endpoints
#
# The published Python package exposes ssrm_init / ssrm_block /
# ssrm_generation_status / ssrm_search on GridJsService but no bundle method and
# no controller base class, so the bundle is read from SsrmEngine directly and
# every response is assembled here.
# -------------------------------------------------------------
def _bad_request(message: str):
    return jsonify({"error": message}), 400


@app.route("/GridJs/SsrmInit", methods=["POST"])
def ssrm_init():
    uid = request.form.get("uid", "")
    sheet_id = request.form.get("sheetId", "")
    locale = request.form.get("locale", "") or "en"
    if not uid or not sheet_id:
        return _bad_request("uid and sheetId are required")
    try:
        payload = gridjs_service.ssrm_init(uid, sheet_id, locale)
    except Exception as error:  # noqa: BLE001 - surfaced as an HTTP status
        return _ssrm_error(error)
    return _json_response(payload)


@app.route("/GridJs/SsrmBlock", methods=["GET"])
def ssrm_block():
    uid = request.args.get("uid", "")
    sheet_id = request.args.get("sheetId", "")
    generation_id = request.args.get("generationId", "")
    block_idx = request.args.get("blockIdx", "")
    if not uid or not sheet_id or not block_idx.isdigit():
        return _bad_request("uid, sheetId and a numeric blockIdx are required")
    try:
        result = gridjs_service.ssrm_block(uid, sheet_id, generation_id, int(block_idx))
    except Exception as error:  # noqa: BLE001 - surfaced as an HTTP status
        return _ssrm_error(error)

    # A block read for a generation the server no longer holds raises
    # FileNotFoundException and becomes a 404, which is what makes the client
    # re-read the sheet. A block that came from a different generation than the
    # one asked for is still served, with X-Ssrm-Current-Generation carrying the
    # live id for the client to compare: GridJsControllerBase does exactly this.
    body = bytes(result.gzip_bytes)
    response = Response(body, status=200, mimetype="application/json")
    # The payload is already gzip-compressed by the engine: pass it through and
    # tell the browser so it decodes it before the client parses the block.
    response.headers["Content-Encoding"] = "gzip"
    response.headers["Content-Type"] = "application/json"
    response.headers["Cache-Control"] = "no-store"
    response.headers["X-Ssrm-Generation"] = result.generation_id or ""
    response.headers["X-Ssrm-Current-Generation"] = result.current_generation_id or ""
    response.headers["X-Ssrm-Data-Version"] = str(result.data_version)
    response.headers["X-Ssrm-Metadata-Version"] = str(result.metadata_version)
    return response


@app.route("/GridJs/SsrmBundle", methods=["GET"])
def ssrm_bundle():
    uid = request.args.get("uid", "")
    sheet_id = request.args.get("sheetId", "")
    generation_id = request.args.get("generationId", "")
    if not uid or not sheet_id or not generation_id:
        return _bad_request("uid, sheetId and generationId are required")
    engine = SsrmEngine.get_or_create()
    try:
        bundle = engine.read_drawing_bundle(uid, sheet_id, generation_id)
    except Exception as error:  # noqa: BLE001 - surfaced as an HTTP status
        # A superseded generation raises InvalidOperationException, and the client
        # needs the live id to re-read its metadata; anything missing on disk
        # (a chart-only sheet has no bundle bytes) raises FileNotFoundException.
        if "InvalidOperation" in _dotnet_error_type(str(error)):
            try:
                current = engine.current_drawing_generation_id(uid, sheet_id) or ""
            except Exception:  # noqa: BLE001 - never mask the original failure
                current = ""
            return jsonify({"error": "stale generation", "currentGenerationId": current}), 409
        return _ssrm_error(error)
    response = Response(bytes(bundle), status=200, mimetype="application/zip")
    response.headers["Cache-Control"] = "no-store"
    response.headers["X-Ssrm-Generation"] = generation_id
    return response


@app.route("/GridJs/SsrmGenerationStatus", methods=["GET"])
def ssrm_generation_status():
    uid = request.args.get("uid", "")
    sheet_id = request.args.get("sheetId", "")
    if not uid or not sheet_id:
        return _bad_request("uid and sheetId are required")
    try:
        payload = gridjs_service.ssrm_generation_status(uid, sheet_id)
    except Exception as error:  # noqa: BLE001 - surfaced as an HTTP status
        return _ssrm_error(error)
    return _json_response(payload)


@app.route("/GridJs/SsrmSearch", methods=["POST"])
def ssrm_search():
    uid = request.form.get("uid", "")
    sheet_id = request.form.get("sheetId", "")
    if not uid or not sheet_id:
        return _bad_request("uid and sheetId are required")
    query = {
        "generationId": request.form.get("generationId", ""),
        "query": request.form.get("query", ""),
        "lookin": request.form.get("lookin", "values"),
        "within": request.form.get("within", "sheet"),
        "searchBy": request.form.get("searchBy", "row"),
        "isCaseSense": _form_flag("iscasesense"),
        "matchWhole": _form_flag("matchwhole"),
        "maxResults": _form_int("maxResults", 500),
    }
    try:
        result = gridjs_service.ssrm_search(
            uid,
            sheet_id,
            query["generationId"],
            query["query"],
            query["lookin"],
            query["within"],
            query["searchBy"],
            query["isCaseSense"],
            query["matchWhole"],
            query["maxResults"],
        )
    except Exception as error:  # noqa: BLE001 - surfaced as an HTTP status
        return _ssrm_error(error)

    # SsrmSearchResult is an object, not JSON: the client reads these exact keys.
    body = {
        "generationId": result.generation_id or "",
        "currentGenerationId": result.current_generation_id or "",
        "stale": bool(result.stale),
        "total": result.total,
        "returned": result.returned,
        "truncated": bool(result.truncated),
        "sheets": [
            {
                "sheetId": sheet.sheet_id,
                "name": sheet.name,
                "generationId": sheet.generation_id or "",
            }
            for sheet in result.sheets
        ],
        "matches": [
            {
                "sheetId": match.sheet_id,
                "ri": match.ri,
                "ci": match.ci,
                "text": match.text,
                "hit": match.hit,
            }
            for match in result.matches
        ],
    }
    # The client retries once against currentGenerationId when it sees 409+stale.
    return jsonify(body), (409 if body["stale"] else 200)


def _form_flag(name: str) -> bool:
    return (request.form.get(name, "") or "").strip().lower() in {"1", "true", "yes"}


def _form_int(name: str, default: int) -> int:
    raw = (request.form.get(name, "") or "").strip()
    return int(raw) if raw.lstrip("-").isdigit() else default


def _json_response(payload):
    """Pass a service JSON string through without re-encoding it."""
    return Response(payload, status=200, mimetype="application/json")


def _dotnet_error_type(message: str) -> str:
    """The wrapped .NET exception name.

    The Python wrapper flattens every .NET exception into one RuntimeError whose
    text starts with ``Proxy error(FileNotFoundException): ...``, and that type
    name is the only thing that distinguishes the cases GridJsControllerBase
    handles with different statuses.
    """
    marker = "Proxy error("
    start = message.find(marker)
    if start < 0:
        return ""
    end = message.find(")", start + len(marker))
    return message[start + len(marker) : end] if end > 0 else ""


def _ssrm_error(error: Exception):
    """Map the SSRM engine exceptions onto the statuses GridJsControllerBase returns.

    QueueFull -> 429, InvalidOperationException -> 409 (the generation was
    superseded), FileNotFoundException -> 404, an argument problem -> 400.
    """
    message = str(error)
    dotnet_type = _dotnet_error_type(message) or type(error).__name__
    if "QueueFull" in dotnet_type or "queuefull" in message.lower():
        return jsonify({"error": message}), 429
    if "InvalidOperation" in dotnet_type or "readonly" in message.lower():
        return jsonify({"error": message, "stale": True}), 409
    if "FileNotFound" in dotnet_type or "not be found" in message:
        return jsonify({"error": message}), 404
    if "Argument" in dotnet_type or "null" in message.lower() or "required" in message.lower():
        return jsonify({"error": message}), 400
    app.logger.exception("SSRM request failed")
    return jsonify({"error": message}), 500


# -------------------------------------------------------------
# Regular GridJs endpoints
# -------------------------------------------------------------
# 2️⃣ Update a cell (POST)
@app.route("/GridJs/UpdateCell", methods=["POST"])
def update_cell():
    p = request.form.get("p")
    uid = request.form.get("uid")
    ret = gridjs_service.update_cell(p, uid)
    return Response(ret, content_type="text/plain; charset=utf-8")


# 3️⃣ Add image (multipart/form-data)
@app.route("/GridJs/AddImage", methods=["POST"])
def add_image():
    uid = request.form.get("uid")
    p = request.form.get("p")
    is_control = request.form.get("control")
    file = request.files.get("image")          # May be None – handled below
    file_bytes = io.BytesIO(file.read()) if file else None
    ret = gridjs_service.add_image(p, uid, is_control, file_bytes)
    return jsonify(ret)


# 4️⃣ Copy image
@app.route("/GridJs/CopyImage", methods=["POST"])
def copy_image():
    uid = request.form.get("uid")
    p = request.form.get("p")
    ret = gridjs_service.copy_image(p, uid)
    return jsonify(ret)


# 5️⃣ Add image by external URL
@app.route("/GridJs/AddImageByURL", methods=["POST"])
def add_image_by_url():
    uid = request.form.get("uid")
    p = request.form.get("p")
    image_url = request.form.get("imageurl")
    ret = gridjs_service.add_image_by_url(p, uid, image_url)
    return jsonify(ret)


# 6️⃣ Retrieve an image (GET)
@app.route("/GridJs/Image", methods=["GET"])
def image():
    img_id = request.args.get("id")
    uid = request.args.get("uid")
    if not img_id or not uid:
        return "Missing required parameters", 400
    image_bytes = gridjs_service.image(uid, img_id)
    return send_file(
        image_bytes,
        as_attachment=False,
        download_name=img_id,
        mimetype="image/png",
    )


# 7️⃣ Retrieve an embedded OLE object (GET)
@app.route("/GridJs/Ole", methods=["GET"])
def ole():
    obj_id = request.args.get("id")
    uid = request.args.get("uid")
    sheet = request.args.get("sheet")
    filename = None
    file_bytes = gridjs_service.ole(uid, sheet, obj_id, filename)
    if filename:
        return send_file(
            io.BytesIO(file_bytes),
            as_attachment=True,
            download_name=filename,
            mimetype=guess_mime_type_from_filename(filename),
        )
    abort(400, "File not found")


# 8️⃣ Batch image URLs (GET)
@app.route("/GridJs/ImageUrl", methods=["GET"])
def image_url():
    img_id = request.args.get("id")
    uid = request.args.get("uid")
    ret = gridjs_service.image_url(options.base_route_name, img_id, uid)
    return jsonify(ret)


# 9️⃣ Per-sheet payload for tabs that stay on the whole-sheet path
@app.route("/GridJs/LazyLoadingStreamJson", methods=["GET"])
def lazy_loading_stream_json():
    uid = request.args.get("uid", "")
    sheet = request.args.get("sheetName", "")
    if not uid or not sheet:
        return _bad_request("uid and sheetName are required")
    buffer = io.BytesIO()
    gridjs_service.lazy_loading_stream_json(buffer, sheet, uid)
    buffer.seek(0)
    return Response(buffer.read(), mimetype="application/json")


# 🔟 Download cached file (GET)
@app.route("/GridJs/GetFile", methods=["GET"])
def get_file():
    file_id = request.args.get("id")
    file_bytes = gridjs_service.get_file(file_id)
    return send_file(
        file_bytes,
        as_attachment=True,
        download_name=file_id,
        mimetype=guess_mime_type_from_filename(file_id),
    )


# 1️⃣1️⃣ Trigger file download (POST)
@app.route("/GridJs/Download", methods=["POST"])
def download():
    p = request.form.get("p")
    uid = request.form.get("uid")
    file_name = request.form.get("file")
    ret = gridjs_service.download(p, uid, file_name)
    return jsonify(ret)


# -------------------------------------------------------------
# Application entry point
# -------------------------------------------------------------
if __name__ == "__main__":
    app.run(
        host="0.0.0.0",
        port=int(os.environ.get("PORT", "2022")),
        # SSRM builds blocks on background workers and the engine keeps one per
        # open workbook alive, so the reloader would leak them on every edit.
        use_reloader=False,
        debug=os.environ.get("FLASK_DEBUG", "").lower() in {"1", "true", "yes"},
    )
