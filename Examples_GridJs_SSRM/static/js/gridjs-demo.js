/* static/js/gridjs-demo.js
   --------------------------------------------------------------
   Step-by-step script that:
   1. Generates a UUID for the session.
   2. Requests the workbook envelope from Flask.
   3. Loads the envelope into GridJs Spreadsheet with the SSRM option block.
   4. Registers the image, download and lazy loading URLs before the data arrives.
   -------------------------------------------------------------- */

(function ($) {
    // ---------- 1. Helper: generate a UUID ----------
    function generateUUID() {
        // Simple RFC4122 version 4 UUID
        return 'xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx'.replace(/[xy]/g, function (c) {
            var r = Math.random() * 16 | 0,
                v = c === 'x' ? r : (r & 0x3 | 0x8);
            return v.toString(16);
        });
    }

    // ---------- 2. Define server URLs ----------
    const queryJsonUrl      = "/GridJs/LoadSpreadsheet";
    const updateUrl         = "/GridJs/UpdateCell";
    const fileDownloadUrl   = "/GridJs/Download";
    const oleDownloadUrl    = "/GridJs/Ole";
    const imageurl          = "/GridJs/ImageUrl";
    const imageuploadurl1   = "/GridJs/AddImage";
    const imageuploadurl2   = "/GridJs/AddImageByURL";
    const imagecopyurl      = "/GridJs/CopyImage";
    const lazyLoadingUrl    = "/GridJs/LazyLoadingStreamJson";
    // ----------------------------------------------------------------
    // SSRM endpoints - written by hand in app.py, because the Python
    // package ships no controller base class. They sit on the same
    // /GridJs prefix as the actions above.
    // ----------------------------------------------------------------
    const ssrmInitUrl       = "/GridJs/SsrmInit";
    const ssrmBlockUrl      = "/GridJs/SsrmBlock";
    const ssrmStatusUrl     = "/GridJs/SsrmGenerationStatus";
    const ssrmSearchUrl     = "/GridJs/SsrmSearch";
    const ssrmBundleUrl     = "/GridJs/SsrmBundle";

    const loadingGifUrl     = "/content/img/loading.gif";
    // Committed sample under static/files, injected by Flask.
    const workbookName      = window.GRIDJS_WORKBOOK || "ssrm-drawings-assets.xlsx";

    const zorder = 1000;               // Canvas Zorder
    let xs;                            // GridJs instance
    const uid = generateUUID();        // Unique session id

    // ---------- 3. Load workbook JSON ----------
    $.ajax({
        url: queryJsonUrl,
        method: "GET",
        data: { uid: uid, filename: workbookName },
        dataType: "text",
        success: function (responseJsonString) {
            const jsondata = typeof responseJsonString === "string"
                ? JSON.parse(responseJsonString)
                : responseJsonString;

            const option = {
                // SSRM is served read-only: the legacy write path refuses any
                // workbook the SSRM engine owns, so the client is constructed in
                // read mode instead of letting an edit reach UpdateCell.
                mode: 'read',
                updateMode: "server",
                updateUrl: updateUrl,
                // UI language (change as needed)
                local: 'en',
                // Resolved while the spreadsheet is constructed, so it has to come
                // from the options; setImageInfo alone is already too late.
                loadingGif: loadingGifUrl,
                // -----------------------------------------------------------------
                // SSRM: the envelope returned by LoadSpreadsheet carries the ssrm
                // flag plus the first row block, so the UI keeps asking for blocks
                // while the visitor scrolls instead of holding 20 000 rows.
                // There is no enable flag: the server decides per sheet.
                // -----------------------------------------------------------------
                ssrm: {
                    initUrl: ssrmInitUrl,
                    blockUrl: ssrmBlockUrl,
                    statusUrl: ssrmStatusUrl,
                    searchUrl: ssrmSearchUrl,
                    bundleUrl: ssrmBundleUrl,
                    overscan: 1,          // extra blocks loaded around the viewport
                    concurrency: 4,       // parallel block requests
                    cacheBlocks: 40,      // blocks kept in memory on the client
                    debounce: 80          // scroll settling time in milliseconds
                }
            };

            loadWithOption(jsondata, option);
        },
        error: function (xhr) {
            console.error("Failed to load spreadsheet:", xhr);
        }
    });

    // ---------- 4. Render the UI ----------
    function loadWithOption(jsondata, option) {
        $('#gridjs-demo-uid').empty();

        const filename = jsondata.filename;
        const activeSheetName = jsondata.actname;

        // Initialise GridJs (x_spreadsheet) and bind to the container
        xs = x_spreadsheet('#gridjs-demo-uid', option);

        // ----------------------------------------------------------------
        // 5. Register the auxiliary URLs BEFORE the data arrives, so every
        // cell and control already points at a real route
        // ----------------------------------------------------------------
        xs.setImageInfo(
            imageurl,
            imageuploadurl1,
            imageuploadurl2,
            imagecopyurl,
            zorder,
            loadingGifUrl
        );
        xs.setFileDownloadInfo(fileDownloadUrl);
        xs.setOleDownloadInfo(oleDownloadUrl);
        xs.setLazyLoadingUrl(lazyLoadingUrl);

        // The whole envelope goes to loadData: for an SSRM workbook the client
        // reads the root uniqueid to key its block requests, not just the sheets.
        xs.loadData(jsondata, activeSheetName)
            .updateCellError(msg => console.error(msg));

        // Hide the bottom sheet bar when tabs are disabled
        if (!jsondata.showtabs) {
            xs.bottombar.hide();
        }

        xs.setUniqueId(jsondata.uniqueid);
        xs.setFileName(filename);

        // ---------- 6. Set the active cell (fallback to A1 if needed) ----------
        if (xs.getActiveSheetName() == activeSheetName) {
            xs.setActiveCell(jsondata.actrow, jsondata.actcol);
        } else {
            // Fallback - set A1 as active cell
            xs.setActiveCell(0, 0);
        }

        xs.setOpenFileUrl("/");
    }

})(jQuery);
