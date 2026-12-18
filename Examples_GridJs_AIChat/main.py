import configparser
import gzip
import hashlib
import io
import mimetypes
import os
import secrets
from pathlib import Path
from uuid import uuid4

from aspose.cellsgridjs import Config, GridJsOptions, GridJsService, PdfCompressionCore, PdfSaveOptions
from flask import Flask, Response, abort, jsonify, render_template, request, send_file, session

from workbook_chat import chat, require_workbook

root = Path(__file__).resolve().parent
config = configparser.ConfigParser()
config.read(root / "config.ini")
app = Flask(__name__)
app.config.update(
    SECRET_KEY=os.getenv("GRIDJS_SESSION_SECRET") or secrets.token_hex(32),
    SESSION_COOKIE_NAME="gridjs_chat",
    SESSION_COOKIE_SAMESITE="Strict",
)
app.register_blueprint(chat)

FILE_DIRECTORY = root / "wb"
UPLOAD_FOLDER = root / "upload"
cache = root / config["DEFAULT"]["CacheDir"]
cache.mkdir(exist_ok=True, parents=True)
license_file = root / config["DEFAULT"]["LicenseFile"]
if license_file.is_file():
    Config.set_license(str(license_file))

# example usage for PdfSaveOptions
pdf_save_opt = PdfSaveOptions()
pdf_save_opt.pdf_compression = PdfCompressionCore.LZW
pdf_save_opt.all_columns_in_one_page_per_sheet = True
# choose sheet index 0 for pdf result
sheet_indices = [0]
pdf_save_opt.set_sheet_set(sheet_indices)

options = GridJsOptions()
options.custom_pdf_save_options = pdf_save_opt
# whether to load worksheets with lazy loading
options.lazy_loading = True
# set storage cache directory for GridJs
options.file_cache_directory = str(cache)
gridjs_service = GridJsService(options)

def workbook_path(filename, uid, uploaded):
    if (not filename or filename.startswith(".") or any(c in filename for c in "/\\:\x00")):
        abort(400)
    folder = UPLOAD_FOLDER / uid if uploaded else FILE_DIRECTORY
    return folder / filename

def binding(path, highlight=False):
    source = ("highlight:" if highlight else "normal:") + str(path)
    return hashlib.sha256(source.encode()).hexdigest()

def editor(path, uid, uploaded, highlight):
    if not path.is_file() or path.is_symlink():
        abort(404)
    # Keep multiple tabs usable without exceeding Flask's signed cookie size.
    grants = list(session.get("workbooks", {}).items())[-11:]
    session["workbooks"] = dict(grants + [(uid, binding(path, highlight))])
    return render_template("uidload.html", filename=path.name, uid=uid, highlight=highlight,
                           fromupload="1" if uploaded else "")

@app.get("/")
@app.get("/list")
def list_files():
    files = sorted(p.name for p in FILE_DIRECTORY.iterdir()
                   if p.is_file() and not p.is_symlink() and not p.name.startswith("."))
    return render_template("list.html", files=files, directory=str(FILE_DIRECTORY))

@app.get("/Xspreadtml")
@app.get("/index")
@app.get("/Uidtml")
def uidtml():
    filename = config["DEFAULT"]["FileName"] if request.path == "/index" else request.args.get("filename")
    path = workbook_path(filename, None, False)
    highlight = request.path == "/Xspreadtml"
    uid = uuid4().hex
    if not highlight:
        for granted, digest in session.get("workbooks", {}).items():
            if digest == binding(path):
                uid = granted
                break
    return editor(path, uid, False, highlight)

@app.post("/upload")
def upload_file():
    file = request.files["file"]
    uid = uuid4().hex
    path = workbook_path(file.filename, uid, True)
    path.parent.mkdir(parents=True)
    file.save(path)
    if not path.stat().st_size:
        path.unlink()
        abort(400)
    return editor(path, uid, True, request.form.get("demotype") == "")

@app.before_request
def check_grid_workbook():
    if request.path.startswith("/GridJs2/") and request.path != "/GridJs2/GetFile":
        require_workbook(request.args.get("uid") if request.method == "GET" else request.form.get("uid"))

@app.get("/GridJs2/DetailStreamJsonWithUid")
def detail_stream_json_with_uid():
    uid = request.args["uid"]
    path = workbook_path(request.args.get("filename"), uid, request.args.get("fromUpload") == "1")
    if session["workbooks"][uid] not in (binding(path), binding(path, True)) or path.is_symlink():
        abort(403)
    output = io.BytesIO()
    with gzip.GzipFile(fileobj=output, mode="wb", compresslevel=9) as stream:
        gridjs_service.detail_stream_json_with_uid(stream, str(path), uid)
    return Response(output.getvalue(), mimetype="application/json",
                    headers={"Content-Encoding": "gzip", "Cache-Control": "no-store"})

@app.route('/GridJs2/LazyLoading', methods=['POST'])
def lazy_loading():
    sheet_name = request.form.get('name', '')
    uid = request.form.get('uid', '')
    if not sheet_name:
        return jsonify({'error': 'sheet_name is required'}), 400
    if not uid:
        return jsonify({'error': 'uid is required'}), 400

    try:

        output = io.BytesIO()
        with gzip.GzipFile(fileobj=output, mode='wb', compresslevel=9) as gzip_stream:
            gridjs_service.lazy_loading_stream_json(gzip_stream, sheet_name, uid)

        response = Response(output.getvalue(), mimetype='application/json')
        response.headers['Content-Encoding'] = 'gzip'

        return response
    except Exception as e:
        return Response(str(e), status=500)

# update action :/GridJs2/UpdateCell
@app.route('/GridJs2/UpdateCell', methods=['POST'])
def update_cell():
    # retrieve form data from the request
    p = request.form.get('p')
    uid = request.form.get('uid')

    # call the UpdateCell method and get the result
    ret = gridjs_service.update_cell(p, uid)

    # return a JSON response, as Flask defaults to returning JSON
    return Response(ret, content_type='text/plain; charset=utf-8')

# add image :/GridJs2/AddImage
@app.route('/GridJs2/AddImage', methods=['POST'])
def add_image():
    uid = request.form.get('uid')
    p = request.form.get('p')
    iscontrol = request.form.get('control')
    file = request.files.get('image')  # 使用 get() 避免 KeyError
    file_bytes = io.BytesIO(file.read()) if file else None
    ret = gridjs_service.add_image(p, uid, iscontrol, file_bytes)
    return jsonify(ret)

# copy image :/GridJs2/CopyImage
@app.route('/GridJs2/CopyImage', methods=['POST'])
def copy_image():
    uid = request.form.get('uid')
    p = request.form.get('p')
    ret = gridjs_service.copy_image(p, uid)
    return jsonify(ret)

# add image by image source url:/GridJs2/AddImageByURL
@app.route('/GridJs2/AddImageByURL', methods=['POST'])
def add_image_by_url():
    uid = request.form.get('uid')
    p = request.form.get('p')
    imageurl = request.form.get('imageurl')
    ret = gridjs_service.add_image_by_url(p, uid, imageurl)
    return jsonify(ret)

# get image :/GridJs2/Image
@app.route('/GridJs2/Image', methods=['GET'])
def image():
    fileid = request.args.get('id')
    uid = request.args.get('uid')

    if fileid is None or uid is None:
        # if required parameters are missing, return an error response
        return 'Missing required parameters', 400
    else:
        # retrieve the image stream
        image_stream = gridjs_service.image(uid, fileid)

         # set the MIME type and attachment filename for the response (if needed)
        mimetype = 'image/png'
        attachment_filename = fileid

        #  send the file stream as the response
        return send_file(
            image_stream,
            as_attachment=False,  # if sending as an attachment
            download_name=attachment_filename,  # filename for download
            mimetype=mimetype
        )

def guess_mime_type_from_filename(filename):
    # guess the MIME type based on the filename
    mime_type, encoding = mimetypes.guess_type(filename)
    if mime_type is None:
        # if not found, return the default binary MIME type
        mime_type = 'application/octet-stream'
    return mime_type

# get ole file: /GridJs2/Ole?uid=&id=
@app.route('/GridJs2/Ole', methods=['GET'])
def ole():
    label = [""]
    data = gridjs_service.ole(request.args["uid"], request.args["sheet"], int(request.args["id"]), label)
    if not data:
        abort(404)
    filename = label[0] or "attachment.bin"
    return send_file(io.BytesIO(bytes(data)), as_attachment=True, download_name=filename,
                     mimetype=guess_mime_type_from_filename(filename))

# get batch zip image file url : /GridJs2/ImageUrl?uid=&id=
@app.route('/GridJs2/ImageUrl', methods=['GET'])
def image_url():
    id = request.args.get('id')
    uid = request.args.get('uid')
    ret = gridjs_service.image_url("/GridJs2", id, uid)
    return jsonify(ret)

# get file: /GridJs2/GetFile?id=&filename=
@app.route('/GridJs2/GetFile', methods=['GET'])
def get_file():
    id = request.args.get('id')

    filebt = gridjs_service.get_file(id)
    mimetype = guess_mime_type_from_filename(id)

            # set the MIME type application/zip
            # use send_file to send a file as a response
            # as_attachment=True Send the file as an attachment，download_name Specify the filename for download
    return send_file(filebt, as_attachment=True, download_name=id, mimetype=mimetype)

# download file :/GridJs2/Download
@app.route('/GridJs2/Download', methods=['POST'])
def download():
    p = request.form.get('p')
    uid = request.form.get('uid')
    filename = request.form.get('file')
    ret = gridjs_service.download(p, uid, filename)
    return jsonify(ret)

if __name__ == "__main__":
    app.run(port=5001)
