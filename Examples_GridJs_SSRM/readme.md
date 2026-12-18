# Load a Large Spreadsheet with GridJs for Python via .NET and the Server-Side Row Model (SSRM)

## Introduction

This example opens a **large worksheet** in the browser without shipping the whole sheet to the client,
using **Aspose.Cells GridJs for Python via .NET** behind Flask.

Normally GridJs serializes an entire worksheet into one JSON payload. That is fine for a few hundred
rows and becomes the bottleneck for tens of thousands: the first request grows, the browser keeps every
cell in memory, and scrolling and searching stall.

With the **Server-Side Row Model (SSRM)** enabled, GridJs instead serves the sheet as **gzip-compressed
row blocks** of a fixed size. The client keeps only the blocks around its viewport, asks the server for
more as the user scrolls, runs search on the server, and receives the sheet's raster drawings (pictures,
shapes, the sheet background) as a separate bundle that is mounted when an anchor scrolls into view;
charts ride along inside the sheet metadata.

The one Python-specific difference: the published `aspose-cells-gridjs-net-python` package ships **no
`GridJsControllerBase`**, so the five SSRM routes are written by hand in `app.py` on top of the service
methods. The response shapes, headers and status codes are the ones the .NET and Java packages produce,
so the same `gridjs-spreadsheet` client works unchanged.

Nothing here needs a build step: the page pulls the spreadsheet UI straight from unpkg.

| Piece | Version |
|---|---|
| `aspose-cells-gridjs-net-python` | **26.12.0** |
| `gridjs-spreadsheet` (unpkg browser build) | 26.12 or newer |
| Flask | 3.x |
| Python | 3.11+ |

## What this demo shows

The sample workbook `static/files/ssrm-drawings-assets.xlsx` is committed, so the demo starts on the
first request. Its four sheets cover both serving paths and the drawing cases that matter — see
[the sample workbook](#the-sample-workbook) for the per-sheet breakdown.

| | |
|---|---|
| Row blocks | `BigSSRM` holds 45 000 rows and is served in 225 gzipped blocks of 200 |
| Whole-sheet fallback | `SmallNormal` has 5 rows, below the activation threshold, so it stays on the regular path |
| Server search | the search box runs against `SsrmSearch`, over rows the client has never received |
| Drawing bundle | pictures arrive as a zip fetched once per generation and mount when their anchor scrolls into view |
| Charts | carried by the sheet metadata instead of the bundle |
| Read-only mode | SSRM owns the workbook, so the client is constructed with `mode: 'read'` |

## Project layout

Only these files are specific to SSRM; the rest is a standard Flask application.

```
Examples_GridJs_SSRM/
├── app.py                          SSRM switch, license, the five hand-written SSRM routes
├── verify_ssrm.py                  checks every endpoint against a running server
├── templates/frameworks.html       launcher
├── templates/index.html            the page: <script> tags and the CDN build
├── static/js/gridjs-demo.js        the client wiring, including the ssrm option block
├── static/content/img/loading.gif  the indicator the client resolves at construction
└── static/files/ssrm-drawings-assets.xlsx   the committed sample workbook
```

## Run the demo locally

Requirements: Python 3.11 or newer, and nothing else.

```bash
python -m venv .venv
.venv/Scripts/activate            # Windows
source .venv/bin/activate         # Linux and macOS
pip install -r requirements.txt
python app.py
```

| Example | URL |
|---|---|
| Launcher | `http://127.0.0.1:2022/` |
| Spreadsheet | `http://127.0.0.1:2022/spreadsheet` |

`PORT` overrides the port and `FLASK_DEBUG=1` turns on the Flask debugger. The reloader stays off on
purpose: SSRM keeps a builder worker per open workbook alive and a reload would leak them.

### About the license

GridJs runs on the Aspose.Cells API, so the demo loads an Aspose.Cells license at startup. It checks
`ASPOSE_LICENSE_PATH`, then `/app/license` (the Docker path), then any `*.lic` file next to the project. The
file name itself is arbitrary, only the `.lic` extension is conventional. **No license file ships with this
example**: point the variable at a copy that stays outside the repository, as in
`ASPOSE_LICENSE_PATH=/secure/Aspose.Cells.lic python app.py`, or drop one next to the project locally.
`*.lic` and `license` are git-ignored and docker-ignored, so a license never reaches the repository or an
image.

Without a license, Aspose.Cells inserts an extra *Evaluation Warning* worksheet. That sheet becomes the
selected tab and shifts the sheet indexes, so the workbook you see is no longer the one this demo
describes and the SSRM client asks for the wrong `sheetId`.

## How SSRM is switched on

### 1. Set the block row size before the service is built

`GridJsService` copies the options into `Config` when it is constructed, so the block size has to be set
first:

```python
options = GridJsOptions()
options.file_cache_directory = CACHE_DIRECTORY
options.base_route_name = "/GridJs"

SSRM_BLOCK_ROW_SIZE = 200
options.ssrm.block_row_size = SSRM_BLOCK_ROW_SIZE

gridjs_service = GridJsService(options)
```

`block_row_size` is both the block size and the activation threshold.
`SsrmOptions.MIN_BLOCK_ROW_SIZE` is **200**, so any value below it is ignored and every sheet keeps the
regular whole-sheet path. A sheet only qualifies when its row count reaches the block size:

| Condition | Result |
|---|---|
| `block_row_size < 200` | SSRM off for the whole application |
| `maxDataRow + 1 < block_row_size` | that sheet stays on the whole-sheet path |
| both satisfied and the workbook is loaded through the streaming call | the sheet is marked `"ssrm": true` |

### 2. Serve the workbook through the streaming call

SSRM metadata is only emitted on the streaming envelope:

```python
buffer = io.BytesIO()
gridjs_service.detail_stream_json_with_uid(buffer, workbook_path, uid)
buffer.seek(0)
return Response(buffer.read(), mimetype="application/json")
```

### 3. Write the five routes yourself

`GridJsControllerBase` carries these actions in the .NET and Java packages; the Python package exposes
the service methods only, so `app.py` maps each one onto a Flask route and reproduces the transport
contract:

| Action | Method | Service call |
|---|---|---|
| `/GridJs/SsrmInit` | POST | `gridjs_service.ssrm_init(uid, sheet_id, locale)` |
| `/GridJs/SsrmBlock` | GET | `gridjs_service.ssrm_block(uid, sheet_id, generation_id, blockIdx)` |
| `/GridJs/SsrmBundle` | GET | `SsrmEngine.get_or_create().read_drawing_bundle(uid, sheet_id, generationId)` |
| `/GridJs/SsrmGenerationStatus` | GET | `gridjs_service.ssrm_generation_status(uid, sheet_id)` |
| `/GridJs/SsrmSearch` | POST | `gridjs_service.ssrm_search(uid, sheet_id, generationId, query, lookin, within, searchBy, isCaseSense, matchWhole, maxResults)` |

`SsrmBundle` has no service method at all, so the zip is read straight from the engine. `SsrmBlock` and
`SsrmSearch` return objects rather than JSON, so the route serializes them with the exact key names the
client reads.

### 4. Stop the builder workers on shutdown

SSRM builds blocks on a background worker per open workbook and keeps it alive for a while. Shutting it
down on process exit releases those workers and their temporary block files immediately:

```python
atexit.register(shutdown_ssrm)   # calls SsrmEngine.get_or_create().shutdown()
```

## The sample workbook

`static/files/ssrm-drawings-assets.xlsx` is committed and read straight from that folder, so the demo
needs no setup step and works from a clean clone on the first request.

The file exists to exercise the boundaries of the feature rather than to look like a business report:

| Sheet | Rows | Why it is there |
|---|---|---|
| `BigSSRM` | 45 000 | well past the 200-row threshold, so blocks, demand injection and server search all get used; one of its two pictures sits at row 5 999, which no first screen can reach |
| `SmallNormal` | 5 | under the threshold, so the same workbook still shows the whole-sheet response next to the block traffic |
| `ChartOnly` | 300 | a chart is served from the metadata `spec`, not from the bundle, so `SsrmBundle` answers 404 for this sheet |
| `RefImage` | 300 | two pictures built from the same image bytes, which the bundle writes once |

Serve a different workbook by setting `GRIDJS_WORKBOOK` to its file name, or by calling
`/GridJs/LoadSpreadsheet?filename=<name>.xlsx` directly. A sheet needs 200 data rows to qualify, so any
workbook works as an SSRM subject once it is large enough.

## Client wiring

The page loads the UI from unpkg and hands it an option object:

```html
<link rel="stylesheet" href="https://unpkg.com/gridjs-spreadsheet/xspreadsheet.css" />
<script src="https://unpkg.com/gridjs-spreadsheet/xspreadsheet.js"></script>
```

`gridjs-spreadsheet` has carried the `ssrm` options since 26.12, so the tag does not need a version
suffix. jQuery and JSZip come from their CDNs too — JSZip because `SsrmBundle` is a zip the client has
to unpack.

### 1. Open the sheet in read mode and pass the SSRM endpoints

```js
const option = {
    // SSRM is served read-only: the legacy write path refuses the workbook.
    mode: 'read',
    updateMode: 'server',
    updateUrl: '/GridJs/UpdateCell',
    local: 'en',
    loadingGif: '/content/img/loading.gif',
    ssrm: {
        initUrl:   '/GridJs/SsrmInit',
        blockUrl:  '/GridJs/SsrmBlock',
        statusUrl: '/GridJs/SsrmGenerationStatus',
        searchUrl: '/GridJs/SsrmSearch',
        bundleUrl: '/GridJs/SsrmBundle',
        overscan: 1,          // extra blocks loaded around the viewport
        concurrency: 4,       // parallel block requests
        cacheBlocks: 40,      // blocks kept in memory on the client
        debounce: 80          // scroll settling time in milliseconds
    }
};
```

`ssrm` is the whole API: there is no `enable` flag and no batch URL. Leaving the block out makes the
client fall back to `/GridJs2/Ssrm*`, which does not exist in this application.

`loadingGif` must come from the options — the client resolves it while constructing the spreadsheet, so
setting it later through `setImageInfo` is already too late and produces a request for
`content/img/updating.gif` relative to the page.

### 2. Hand `loadData` the whole envelope

```js
xs = x_spreadsheet('#gridjs-demo-uid', option);
xs.setImageInfo(imageUrl, imageUploadUrl1, imageUploadUrl2, imageCopyUrl, 1000, '/content/img/loading.gif');
xs.setFileDownloadInfo('/GridJs/Download');
xs.setOleDownloadInfo('/GridJs/Ole');
xs.setLazyLoadingUrl('/GridJs/LazyLoadingStreamJson');
xs.loadData(jsondata, activeSheetName);
```

For an SSRM workbook the client reads the **root** `uniqueid` to key its block requests, so `loadData`
takes the envelope, not `jsondata.data`. Passing only the sheets throws
`SSRM envelope requires a non-empty root uniqueid`.

### 3. Know the sheet identifier

Every SSRM request carries `sheetId`, and the server resolves it as `"s" + sheetIndex` — `s0` for the
first sheet, `s1` for the second. A sheet *name* or a plain index is rejected.

## Endpoint reference

| Action | Method | Parameters | Response |
|---|---|---|---|
| `/GridJs/LoadSpreadsheet` | GET | `filename`, `uid` | JSON envelope; qualifying sheets carry `"ssrm": true`, `"sheetid": "s0"` and the first block |
| `/GridJs/SsrmInit` | POST | form: `uid`, `sheetId`, `locale` | JSON: `generationId`, `sourceRevision`, `dataVersion`, `metadataVersion`, `blockRowSize`, `rowCount`, `totalBlocks`, `firstBlocks[]`, `metadata` |
| `/GridJs/SsrmBlock` | GET | `uid`, `sheetId`, `generationId`, `blockIdx` | `application/json`, `Content-Encoding: gzip`, plus `X-Ssrm-Generation`, `X-Ssrm-Current-Generation`, `X-Ssrm-Data-Version`, `X-Ssrm-Metadata-Version` |
| `/GridJs/SsrmBundle` | GET | `uid`, `sheetId`, `generationId` | `application/zip`: `p.<id>.<tick>` pictures, `s.<id>.<tick>` shapes, `bg_<tick>` sheet background; **404** when the sheet has no raster drawing, which happens on a chart-only sheet |
| `/GridJs/SsrmGenerationStatus` | GET | `uid`, `sheetId` | JSON: `activeWorkbookHolders`, `maxActiveBuilders`, `blocksGenerated`, `blocksCopied`, `demandInjected`, `generationsCreated`, per-`builder` and per-`generation` state |
| `/GridJs/SsrmSearch` | POST | form: `uid`, `sheetId`, `generationId`, `query`, `lookin`, `within`, `searchBy`, `iscasesense`, `matchwhole`, `maxResults` | JSON: `total`, `returned`, `truncated`, `sheets[]`, `matches[]` where each match is `{sheetId, ri, ci, text, hit}` |

`metadata` from `SsrmInit` is what the client renders around the blocks: `colCount`, `cols`, `styles`,
`stylesChecksum`, `merges`, `freezeRows`, `drawings` and, when the sheet sets one, `bgimage`. `drawings`
is a wrapper — `{count, truncated, bundle, items[]}` — and every item carries its `type` (`Picture`,
`TextBox`, `Oval`, `Chart`), its `kind` (`picture`, `shape`, `chart`), its cell anchor and its pixel box,
so the client knows which block must be loaded before it mounts the object. A picture or shape item also
carries the `tick` that names its entry inside the bundle, while identical image bytes are written once;
a chart item has no `tick` but a `spec` object holding the whole chart model, so charts never need the zip.
The client renders a chart from that `spec` and paints it onto the drawing layer, which is why the
`ChartOnly` sheet displays its chart while `SsrmBundle` answers 404 for it.

The status codes match the other two packages:

| Situation | Status | Body |
|---|---|---|
| `uid` or `sheetId` missing, or a `sheetId` that is not `"s" + index` | 400 | `{"error": …}` |
| `blockIdx` outside `0 .. totalBlocks-1` | 400 | `{"error": …}` |
| `SsrmBlock` for a generation the server no longer holds | 404 | `{"error": …}` |
| `SsrmBundle` for a sheet with no picture or shape to serve | 404 | `{"error": …}` |
| `SsrmBundle` for a superseded generation | 409 | `{"error": "stale generation", "currentGenerationId": …}` |
| `SsrmSearch` for a superseded generation | 409 | the normal result with `stale: true` and `currentGenerationId` |

The .NET and Java actions answer these cases with the bare status; the Flask routes add a JSON
`error` body because the Python service flattens the .NET exception into one message. The status codes
themselves are the ones `GridJsControllerBase` produces, and they are taken from the wrapped exception
type: `ArgumentException` or `ArgumentOutOfRangeException` gives 400, `FileNotFoundException` gives 404,
`InvalidOperationException` gives 409 and `SsrmQueueFullException` gives 429.

## Checking that SSRM is actually on

`verify_ssrm.py` walks the whole contract with nothing but the standard library:

```bash
python verify_ssrm.py http://127.0.0.1:2022
```

It asserts the `ssrm` flag on `BigSSRM`, `ChartOnly` and `RefImage` and its absence on `SmallNormal`, the
block size and the 45 000 row and 225 block counts, that pictures carry a `tick` while charts carry an
inline `spec` instead, the gzip encoding and the four `X-Ssrm-*` headers on a block, that the block really
starts at the row its index implies and holds the value search later finds, that every bundle entry is a
decodable PNG, that the two `BigSSRM` pictures get two entries while the two `RefImage` pictures share
one, that a chart-only sheet answers **404** for its bundle, and the error contract: **400** for missing
parameters or an out-of-range `blockIdx`, **404** for a block of a superseded generation and **409** for
its bundle. The last line is `ALL CHECKS PASSED`, and the script exits non-zero when any check fails.

Or open the page and look at the Network tab. A workbook on the regular path produces one
`LoadSpreadsheet` response containing everything. An SSRM workbook produces:

1. `LoadSpreadsheet` — small, because it carries only the metadata and the first block.
2. `SsrmBundle` — the drawing zip, fetched once per generation.
3. `SsrmBlock?...&blockIdx=N` — a handful per scroll, gzipped.

## Known limitations in 26.12

**An SSRM workbook is read-only, and the client has to match.** The legacy write path refuses any
workbook the SSRM engine owns, including its small non-SSRM sheets:

```
POST /GridJs/UpdateCell  ->  200
{"Error":"Workbook '…' is owned by SSRM; use SsrmApplyOperationsAsync."}
```

`ssrm_apply_operations` is on `GridJsService`, and there is no HTTP route or client entry point for it
in this version, so the option object sets `mode: 'read'`. Without it the UI looks editable, the first
keystroke posts to `UpdateCell`, and the message above is what the `updateCellError` handler receives.

## Common issues and tips

| Symptom | Cause |
|---|---|
| One large `LoadSpreadsheet` response, no `SsrmBlock` traffic | `block_row_size` is below 200, the sheet has fewer rows than the block size, or the workbook was served by the non-streaming call |
| The sheet accepts a keystroke and then shows an error | `mode: 'read'` is missing from the options, so the edit reaches the rejected write path |
| `SsrmInit` returns **400** | `uid` or `sheetId` was not sent as form fields, or `sheetId` is not `"s" + index` |
| `SsrmInit` returns **500** | no workbook is loaded under that `uid` — the engine throws before the action's `catch` clauses can classify it, in all three packages |
| `SsrmBlock` returns **404** | the client held a stale `generationId`, usually after the workbook was rebuilt |
| `SsrmBundle` returns **404** on a sheet that is otherwise fine | the sheet has no picture or shape to serve, so there is no zip; charts come from the metadata and need no bundle |
| `SSRM envelope requires a non-empty root uniqueid` | `loadData` was given the sheets array instead of the whole envelope |
| `content/img/updating.gif` 404 | `loadingGif` was not supplied in the client options |
| Drawings never appear | the workbook has no objects anchored below the first screen, or the bundle request failed — check the `SsrmBundle` entry |
| An extra *Evaluation Warning* tab and the wrong active sheet | no Aspose.Cells license was found at startup |
| `ModuleNotFoundError: aspose` | the virtual environment was not created; run `pip install -r requirements.txt` |

## Run with Docker

`Dockerfile` and `compose.yaml` install the Python runtime into one image; there is no frontend stage
because the browser build comes from unpkg.

```bash
docker compose up --build
```

Open `http://localhost:2022`. No license is baked into the image: `*.lic` and `license` are listed in
`.dockerignore`. To run the container licensed, bind-mount one onto the path the app checks, for instance
`-v /secure/Aspose.Cells.lic:/app/license:ro`; without it the demo still runs and simply carries the
evaluation sheet.

The sample workbook travels with the source into `/app/static/files`, and the SSRM block cache lives in
`/app/cache`, exposed as a named volume so rebuilt images do not discard generated blocks.

## Demo and source code

The `Examples_GridJs_SSRM` folder holds the complete source. Browse it on GitHub alongside the
[Simple](../Examples_GridJs_Simple), [feature-rich](../Examples_GridJs) and
[Redaction](../Examples_GridJs_Redaction) examples, or the matching
[.NET](https://github.com/aspose-cells/Aspose.Cells.Grid-for-.NET) and
[Java](https://github.com/aspose-cells/Aspose.Cells.Grid-for-Java) SSRM examples.

## Additional Resources

- [Product Page](https://products.aspose.com/cells/python-net)
- [Docs](https://docs.aspose.com/cells/python-net/aspose-cells-gridjs/)
- [API Reference](https://reference.aspose.com/cells/python-net/aspose.cellsgridjs/)
- [Free Support](https://forum.aspose.com/c/cells)
- [Temporary License](https://purchase.aspose.com/temporary-license)
