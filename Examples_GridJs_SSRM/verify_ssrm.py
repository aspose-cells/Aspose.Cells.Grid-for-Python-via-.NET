# Verify the SSRM endpoints against a running demo server.
# Usage: python verify_ssrm.py [base_url]
import gzip
import io
import json
import sys
import urllib.error
import urllib.parse
import urllib.request
import uuid
import zipfile

BASE = (sys.argv[1] if len(sys.argv) > 1 else "http://127.0.0.1:2022").rstrip("/")
WORKBOOK = "ssrm-drawings-assets.xlsx"
BLOCK_ROW_SIZE = 200
BIG_ROWS = 45000
FAILURES = []


def raw(url, data=None, headers=None, method=None):
    req = urllib.request.Request(url, data=data, headers=headers or {}, method=method)
    try:
        with urllib.request.urlopen(req, timeout=180) as resp:
            return resp.status, dict(resp.headers), resp.read()
    except urllib.error.HTTPError as err:
        return err.code, dict(err.headers), err.read()


def expect(condition, label):
    """Record one contract check so the exit status says whether SSRM is really on."""
    print("   " + ("ok   " if condition else "FAIL ") + label)
    if not condition:
        FAILURES.append(label)


def ssrm_init(uid, sheet_id):
    status, _, body = raw(
        BASE + "/GridJs/SsrmInit",
        data=urllib.parse.urlencode({"uid": uid, "sheetId": sheet_id, "locale": "en"}).encode(),
        headers={"Content-Type": "application/x-www-form-urlencoded"},
        method="POST",
    )
    try:
        payload = json.loads(body)
    except ValueError:
        payload = {}
    return status, payload


def bundle(uid, sheet_id, generation_id):
    return raw(
        BASE + "/GridJs/SsrmBundle?"
        + urllib.parse.urlencode({"uid": uid, "sheetId": sheet_id, "generationId": generation_id})
    )


def zip_names(body):
    if not zipfile.is_zipfile(io.BytesIO(body)):
        return []
    return zipfile.ZipFile(io.BytesIO(body)).namelist()


def main():
    uid = str(uuid.uuid4())
    print("uid =", uid)

    status, _, body = raw(BASE + "/GridJs/LoadSpreadsheet?" + urllib.parse.urlencode({"filename": WORKBOOK, "uid": uid}))
    envelope = json.loads(body)
    print("\n[LoadSpreadsheet] http", status, "bytes", len(body))
    print("  root uniqueid :", repr(envelope.get("uniqueid")))
    print("  filename      :", envelope.get("filename"), "| actname:", envelope.get("actname"),
          "| actrow:", envelope.get("actrow"), "| actcol:", envelope.get("actcol"),
          "| showtabs:", envelope.get("showtabs"))
    for sheet in envelope["data"]:
        print("  sheet", sheet.get("name"), "sheetid", sheet.get("sheetid"), "ssrm", sheet.get("ssrm"))
    sheets = {sheet.get("name"): sheet for sheet in envelope["data"]}
    expect(status == 200, "LoadSpreadsheet answers 200")
    expect(bool(envelope.get("uniqueid")), "the envelope carries a root uniqueid")
    expect(len(sheets) == 4, "the sample workbook exposes four sheets")
    expect(sheets.get("BigSSRM", {}).get("ssrm") is True, "BigSSRM is marked ssrm")
    expect(sheets.get("BigSSRM", {}).get("sheetid") == "s0", "BigSSRM carries sheetid s0")
    expect(sheets.get("ChartOnly", {}).get("ssrm") is True, "the 300 row ChartOnly sheet is ssrm too")
    expect(sheets.get("RefImage", {}).get("ssrm") is True, "the 300 row RefImage sheet is ssrm too")
    expect(not sheets.get("SmallNormal", {}).get("ssrm"), "SmallNormal stays on the whole-sheet path")
    expect(bool(sheets.get("SmallNormal", {}).get("rows")), "SmallNormal ships its rows in the envelope")

    status, init = ssrm_init(uid, "s0")
    print("\n[SsrmInit s0] http", status)
    for key in ("generationId", "sourceRevision", "dataVersion", "metadataVersion",
                "blockRowSize", "rowCount", "totalBlocks"):
        print("  ", key, "=", init.get(key))
    meta = init.get("metadata") or {}
    print("   metadata keys:", sorted(meta.keys()))
    print("   colCount", meta.get("colCount"), "| cols", len(meta.get("cols") or []),
          "| styles", len(meta.get("styles") or []), "| stylesChecksum", meta.get("stylesChecksum"),
          "| merges", len(meta.get("merges") or []), "| freezeRows", meta.get("freezeRows"))
    drawings = meta.get("drawings") or {}
    print("   drawings: count", drawings.get("count"), "truncated", drawings.get("truncated"),
          "bundle", drawings.get("bundle"))
    for item in drawings.get("items") or []:
        anchor = item.get("anchor") or {}
        print("     ", item.get("type"), item.get("kind"), "id", item.get("id"), "tick", item.get("tick"),
              "strid", item.get("strid"), "size", item.get("width"), "x", item.get("height"),
              "anchor r/c", anchor.get("row"), anchor.get("col"), "spec", bool(item.get("spec")))
    print("   bgimage:", meta.get("bgimage"))
    gen = init.get("generationId", "")
    items = drawings.get("items") or []
    pictures = [item for item in items if item.get("kind") == "picture"]
    charts = [item for item in items if item.get("kind") == "chart"]
    expect(status == 200 and bool(gen), "SsrmInit returns a generationId")
    expect(init.get("blockRowSize") == BLOCK_ROW_SIZE, "SsrmInit uses blockRowSize 200")
    expect(init.get("rowCount") == BIG_ROWS, "SsrmInit reports 45 000 rows on BigSSRM")
    expect(init.get("totalBlocks") == BIG_ROWS // BLOCK_ROW_SIZE, "totalBlocks is rowCount / blockRowSize")
    expect(len(meta.get("styles") or []) > 0, "metadata carries the shared style table")
    expect(drawings.get("count") == 4, "metadata lists the four drawing objects")
    expect(bool(drawings.get("bundle")), "metadata names the drawing bundle")
    expect(len(pictures) == 2 and len(charts) == 2, "two pictures and two charts are described")
    expect(all(item.get("tick") for item in pictures), "every picture names a tick for its bundle entry")
    expect(all(item.get("spec") and not item.get("tick") for item in charts),
           "a chart travels as an inline spec instead of a bundle entry")
    expect(any((item.get("anchor") or {}).get("row", 0) > 1000 for item in pictures),
           "one picture is anchored far below the first screen")

    status, headers, body = raw(BASE + "/GridJs/SsrmBlock?" + urllib.parse.urlencode(
        {"uid": uid, "sheetId": "s0", "generationId": gen, "blockIdx": 3}))
    print("\n[SsrmBlock blockIdx=3] http", status, "bytes", len(body))
    for key in sorted(headers):
        if key.lower().startswith("x-ssrm") or key.lower() in ("content-type", "content-encoding"):
            print("  ", key, ":", headers[key])
    block = json.loads(gzip.decompress(body) if body[:2] == b"\x1f\x8b" else body)
    rows = block.get("rows") if isinstance(block, dict) else None
    print("   block keys:", sorted(block.keys()) if isinstance(block, dict) else type(block).__name__)
    if isinstance(rows, dict) and rows:
        keys = sorted(rows, key=lambda k: int(k))
        print("   row count:", len(rows), "| first:", json.dumps(rows[keys[0]])[:150])
        print("   last :", json.dumps(rows[keys[-1]])[:150])
    expect(status == 200, "SsrmBlock answers 200")
    expect(headers.get("Content-Encoding", "").lower() == "gzip", "SsrmBlock is gzip encoded")
    expect(headers.get("Content-Type", "").startswith("application/json"), "SsrmBlock is application/json")
    for name in ("X-Ssrm-Generation", "X-Ssrm-Current-Generation", "X-Ssrm-Data-Version", "X-Ssrm-Metadata-Version"):
        expect(bool(headers.get(name)), f"SsrmBlock sends {name}")
    expect(block.get("startRow") == 3 * BLOCK_ROW_SIZE, "block 3 starts at row 600")
    expect(block.get("rowCount") == BLOCK_ROW_SIZE, "block 3 carries a full 200 rows")
    cell = ((rows or {}).get(str(3 * BLOCK_ROW_SIZE)) or {}).get("cells", {}).get("0", {})
    expect(cell.get("text") == "s1r601c1", "block 3 row 600 holds the expected value")

    status, headers, body = bundle(uid, "s0", gen)
    print("\n[SsrmBundle s0] http", status, "bytes", len(body), "| content-type:", headers.get("Content-Type"))
    names = zip_names(body)
    print("   entries:", names)
    for name in names:
        data = zipfile.ZipFile(io.BytesIO(body)).read(name)
        print("     ", name, "png" if data[:8] == b"\x89PNG\r\n\x1a\n" else "NOT PNG", len(data), "bytes")
    expect(status == 200, "SsrmBundle answers 200")
    expect((headers.get("Content-Type") or "").startswith("application/zip"), "SsrmBundle is application/zip")
    expect(bool(names), "the bundle is a readable zip")
    expect(sorted(name.split(".")[0] for name in names) == ["p", "p"],
           "the bundle holds the two pictures and nothing else")
    expect(len(names) == 2 and len({name.split(".")[1] for name in names}) == 2,
           "each picture gets its own bundle entry")

    # RefImage draws the same image twice, and the bundle stores the bytes once.
    status, ref_init = ssrm_init(uid, "s3")
    ref_items = (ref_init.get("metadata") or {}).get("drawings", {}).get("items") or []
    status_ref, _, ref_body = bundle(uid, "s3", ref_init.get("generationId", ""))
    ref_names = zip_names(ref_body)
    print("\n[SsrmBundle s3] http", status_ref, "entries", ref_names,
          "| pictures", len(ref_items))
    expect(len(ref_items) == 2, "RefImage describes two pictures")
    expect(len({item.get("tick") for item in ref_items}) == 1, "both pictures share one image tick")
    expect(status_ref == 200 and len(ref_names) == 1, "the bundle writes the shared image once")

    # A chart is metadata only, so a sheet whose drawings are charts has no raster bundle.
    status, chart_init = ssrm_init(uid, "s2")
    chart_items = (chart_init.get("metadata") or {}).get("drawings", {}).get("items") or []
    status_chart, _, chart_body = bundle(uid, "s2", chart_init.get("generationId", ""))
    print("\n[SsrmBundle s2 (chart only)] http", status_chart, "bytes", len(chart_body))
    expect(len(chart_items) == 1 and chart_items[0].get("kind") == "chart", "ChartOnly carries one chart")
    expect(status_chart == 404, "a chart only sheet has no drawing bundle to serve")

    status, _, body = raw(BASE + "/GridJs/SsrmGenerationStatus?" + urllib.parse.urlencode({"uid": uid, "sheetId": "s0"}))
    print("\n[SsrmGenerationStatus] http", status)
    print("  ", json.dumps(json.loads(body))[:300])
    expect(status == 200, "SsrmGenerationStatus answers 200")
    expect("blocksGenerated" in body.decode("utf-8", "replace"), "SsrmGenerationStatus reports block counters")

    status, _, body = raw(BASE + "/GridJs/SsrmSearch",
                          data=urllib.parse.urlencode({
                              "uid": uid, "sheetId": "s0", "generationId": gen, "query": "s1r601c1",
                              "lookin": "values", "within": "sheet", "searchBy": "row",
                              "iscasesense": "false", "matchwhole": "false", "maxResults": "20"}).encode(),
                          headers={"Content-Type": "application/x-www-form-urlencoded"}, method="POST")
    found = json.loads(body)
    print("\n[SsrmSearch] http", status, "| total", found.get("total"), "returned", found.get("returned"),
          "truncated", found.get("truncated"))
    print("   matches:", json.dumps(found.get("matches")[:3]))
    expect(status == 200 and found.get("total", 0) >= 1, "server side search finds a value in an unloaded block")
    hit = (found.get("matches") or [{}])[0]
    expect(hit.get("sheetId") == "s0" and hit.get("ri") == 600, "the match points at sheet s0 row 600")

    # Below the activation threshold the sheet still gets a generation of its own:
    # the gate lives in LoadSpreadsheet, not in SsrmInit.
    status, _ = ssrm_init(uid, "s1")
    print("[SsrmInit sheetId=s1 (below the gate)] http", status)
    expect(status == 200, "SsrmInit accepts a non-SSRM sheet id")

    status, _, body = raw(BASE + "/GridJs/SsrmBlock?" + urllib.parse.urlencode(
        {"uid": uid, "sheetId": "s0", "generationId": "stale-generation", "blockIdx": 0}))
    print("[SsrmBlock stale generation] http", status, body[:160])
    expect(status == 404, "a block for a superseded generation is a 404")

    status, _, body = bundle(uid, "s0", "stale-generation")
    print("[SsrmBundle stale generation] http", status, body[:160])
    expect(status in (404, 409), "a bundle for a superseded generation is a 404 or 409")

    status, _, body = raw(BASE + "/GridJs/SsrmBlock?" + urllib.parse.urlencode(
        {"uid": uid, "sheetId": "s0", "generationId": gen, "blockIdx": 10 ** 6}))
    print("[SsrmBlock blockIdx out of range] http", status, body[:160])
    expect(status == 400, "a block index past the last block is a 400")

    status, _ = ssrm_init("", "")
    print("[SsrmInit missing params] http", status)
    expect(status == 400, "SsrmInit without uid or sheetId is a 400")

    # A second load with the same uid must not corrupt the session.
    status, _, body = raw(BASE + "/GridJs/LoadSpreadsheet?" + urllib.parse.urlencode({"filename": WORKBOOK, "uid": uid}))
    print("[LoadSpreadsheet same uid again] http", status, "bytes", len(body), body[:80])
    expect(status == 200, "reloading the same uid still answers 200")

    print("\n" + ("ALL CHECKS PASSED" if not FAILURES else f"{len(FAILURES)} CHECK(S) FAILED"))
    for label in FAILURES:
        print("  failed:", label)
    return 1 if FAILURES else 0


if __name__ == "__main__":
    sys.exit(main())
