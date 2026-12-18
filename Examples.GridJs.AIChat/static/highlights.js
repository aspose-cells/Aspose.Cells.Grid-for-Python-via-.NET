// The highlight demo uses the same custom menu as the .NET GridJS example.
function configureHighlights(option, loadNormalContext) {
    let isHighlightAll = false;
    let isShowHighlight = false;
    const highlightStyle = { 'color': 'rgba(251, 12, 251, 0.2)' };

    const onMyActionClick1 = (sheet) => {
    console.log('my action clicked1' + sheet.data.name);
    };
    const enableHighlightFeature = (sheet, isenable) => {
        isShowHighlight = isenable;
        if (isenable) {
            sheet.showHighlights(highlightStyle);
            sheet.updateCustomContextMenuItem('key6', {  'text': 'hide highlight  ', 'callback': showOrHideHighlight});
        } else {
            sheet.hideHighlights();
            sheet.updateCustomContextMenuItem('key6', { 'text': 'enable highlight  ', 'callback': showOrHideHighlight });
        }

    }
    const hideSelectImage = (sheet,selectedObj) => {

        selectedObj.setVisible(false);
    }
    const highlightSelectImage = (sheet, selectedObj) => {

        enableHighlightFeature(sheet, true);
        sheet.removeHighlightInverseRange();

        if (selectedObj) {

            if (selectedObj.type === 'Picture') {
                sheet.addHighlightImage(selectedObj.id);
            } else {
                sheet.addHighlightShape(selectedObj.id);
                if (selectedObj.type === 'TextBox') {

                    selectedObj.addHighlight(0, selectedObj.text.length / 2);
                }
            }
        }

    };
    const removehighlightSelectImage = (sheet, selectedObj) => {

        if (selectedObj) {

            if (selectedObj.type === 'Picture') {
                sheet.removeHighlightImage(selectedObj.id);
            } else {
                sheet.removeHighlightShape(selectedObj.id);
                if (selectedObj.type === 'TextBox') {

                    selectedObj.removeHighlight(0, selectedObj.text.length / 2);
                }
            }
        }

    };
    const highlightSelect = (sheet) => {

        enableHighlightFeature(sheet, true);
        sheet.removeHighlightInverseRange();

         const img = sheet.selector.getObj();
         if (img) {

             if (img.type === 'Picture') {
                 sheet.addHighlightImage(img.id);
             } else {
                 sheet.addHighlightShape(img.id);
             }
        } else {

            const r = sheet.selector.range;
            sheet.addHighlightRange(r.sri, r.sci, r.eri, r.eci);
            sheet.table.render();
         }

    };
    const highlightInverseRange = (sheet) => {
        sheet.delCustomContextMenuItems(['key4']);
        const range = sheet.getHighlightInverseRange();
        if (range) {

            sheet.removeHighlightInverseRange();

            sheet.insertCustomContextMenuItem({ 'key': 'key4', 'text': 'highlight inverse range for select ', 'callback': highlightInverseRange }, 4);
        } else {

            enableHighlightFeature(sheet, true);

            const r = sheet.selector.range;
            sheet.setHighlightInverseRange(r.sri, r.sci, r.eri, r.eci);
            sheet.insertCustomContextMenuItem({ 'key': 'key4', 'text': 'remove highlight inverse range  ', 'callback': highlightInverseRange }, 4);
        }
        sheet.table.render();
    };

    const customHighlightImage = (ishighlight, imgobj) => {
        imgobj.filters[0] = ishighlight ? new fabric.Image.filters.Sepia() : false;
        imgobj.applyFilters();
    }

    const setCustomHighlighImageFunc = (sheet) => {
        sheet.setCustomHighlightImgFunc(customHighlightImage);
    }
    const removeCustomHighlighImageFunc = (sheet) => {
        sheet.setCustomHighlightImgFunc(undefined);
    }

    const highlightAll = (sheet) => {

        enableHighlightFeature(sheet,true);

        isHighlightAll = !isHighlightAll;
        sheet.setHighlightAll(isHighlightAll);

        sheet.updateCustomContextMenuItem('key5', { 'text': 'highlight all to be->' + !isHighlightAll });

    };
    const showOrHideHighlight = (sheet) => {
        enableHighlightFeature(sheet, !isShowHighlight);
        sheet.table.render();

    };

    function showTextHighlightForm(sheet) {
        const range = sheet.selector.range;
        if (range.eci !== range.sci || range.eri !== range.sri) return;
        const text = sheet.data.getSelectedCell()?.text || '';
        const input = $('<textarea rows="4" cols="50">').val(text);
        $('<div title="text highlight">').append(input).dialog({
            buttons: [{
                text: 'ok',
                click: function () {
                    enableHighlightFeature(sheet, true);
                    sheet.addHighlightText(range.sri, range.sci, input[0].selectionStart, input[0].selectionEnd);
                    $(this).dialog('close');
                }
            }],
            close: function () { $(this).dialog('destroy').remove(); }
        });
    }

    option.showContextmenu = true;
    option.contextMenuItems = {
        usedefault: false,
        customItems: [{ 'key': 'key1', 'text': '↓↓↓this is a custom context menu↓↓↓', 'callback': onMyActionClick1 },
        { 'key': 'key2', 'text': 'click to load normal context menu', 'callback': loadNormalContext },
        { 'key': 'divider' },
        { 'key': 'key3', 'text': 'add select area or image/shape to highlight  ', 'callback': highlightSelect },
        { 'key': 'key4', 'text': 'highlight inverse range for select ', 'callback': highlightInverseRange },
        { 'key': 'key5', 'text': 'highlight all to be->' + !isHighlightAll, 'callback': highlightAll },
        { 'key': 'key6', 'text': 'hide highlight  ', 'callback': showOrHideHighlight },
        { 'key': 'key7', 'text': 'text highlight  ', 'callback': showTextHighlightForm },
        ]
    };
    return function (xs) {
        xs.setVisibleFilter((sheet, shape) => sheet.data.name !== 'Sheet1 (2)' || shape.type === 'TextBox');
        xs.sheet.addCustomContextMenuItems([{ 'key': 'key8', 'text': 'set self defined image highlight function', 'callback': setCustomHighlighImageFunc }, { 'key': 'key9', 'text': 'use default highlight image func ', 'callback': removeCustomHighlighImageFunc }]);
        const customImageItems = [
            { 'key': 'RemovePicHighlight', 'text': 'remove select image/shape to highlight  ', 'callback': removehighlightSelectImage },
            { 'key': 'PicHighlight', 'text': 'add select image/shape to highlight  ', 'callback': highlightSelectImage },
                        { 'key': 'divider' },
            { 'key': 'Hide', 'text': 'hide select image/shape    ', 'callback': hideSelectImage },

        ];
        xs.sheet.addImageContextMenuItems(customImageItems);
    };
}
