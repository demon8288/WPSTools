"use strict";

// Split a single cell in place. All checks must finish before unmerging it.
function splitLines(app) {
    const sheet = app.ActiveSheet;
    const selection = app.Selection;
    const hint = "请只选中一个含换行的普通单元格或合并单元格。";
    if (sheet?.Type !== -4167 || selection?.Areas?.Count !== 1) throw new Error(hint);
    const source = selection.Cells.Item(1, 1).MergeArea;
    if (selection.CountLarge !== 1 && selection.Address() !== source.Address()) throw new Error(hint);
    if (app.ActiveWindow.SelectedSheets.Count !== 1) {
        throw new Error("请先取消工作表组合，只在一张工作表中拆分。");
    }
    if (sheet.ProtectContents) throw new Error("当前工作表已受保护，无法拆分单元格。");

    function overlaps(range, items, property) {
        const count = items?.Count || 0;
        for (let i = 1; i <= count; i++) {
            const other = items.Item(i)[property];
            if (other?.Row > 0 && app.Intersect(range, other)) return true;
        }
        return false;
    }

    function validate(range) {
        // WPS returns a mixed state for a partially hidden range.
        if (range.EntireRow.Hidden !== false || range.EntireColumn.Hidden !== false) {
            throw new Error("拆分范围含隐藏或筛选掉的行列，请先显示后再拆分。");
        }
        // HasSpill can be null even for a completely empty range in WPS.
        // CountA and HasFormula also cover occupied cells in a mixed destination.
        if (range.HasFormula !== false || range.HasArray !== false || range.HasSpill === true) {
            throw new Error("拆分范围含公式或数组结果。为保留公式，请只选取普通文本。");
        }
        if (range.Hyperlinks.Count) throw new Error("拆分范围含超链接，请避开链接所在的单元格。");
        if (overlaps(range, sheet.Comments, "Parent") || overlaps(range, sheet.CommentsThreaded, "Parent")) {
            throw new Error("拆分范围含批注或备注，请避开这些单元格，以免拆分时丢失内容。");
        }
        if (overlaps(range, sheet.ListObjects, "Range")) {
            throw new Error("拆分范围与智能表格重叠，请在普通单元格区域拆分。");
        }
        if (overlaps(range, sheet.PivotTables(), "TableRange2")) {
            throw new Error("拆分范围与数据透视表重叠，请在普通单元格区域拆分。");
        }
    }

    validate(source);
    const first = source.Cells.Item(1, 1);
    const original = first.Value2;
    if (typeof original !== "string" || !/[\r\n]/.test(original)) {
        throw new Error("单元格内没有换行符。请用 Alt+Enter 插入换行，列宽造成的自动折行不会拆分。");
    }
    const lines = original.split(/\r\n?|\n/);
    if (source.Row + lines.length - 1 > sheet.Rows.Count) {
        throw new Error("工作表剩余行数不足，无法放下全部内容。");
    }
    const rows = source.Rows.Count;
    if (lines.length > rows) {
        const extra = Table.box(sheet, source.Row + rows, source.Column, lines.length - rows);
        if (extra.MergeCells !== false || app.WorksheetFunction.CountA(extra) !== 0) {
            throw new Error(`拆分需要使用下方的 ${extra.Address(false, false)}，其中已有内容、公式或合并单元格。请先留出空白位置，本次未作修改。`);
        }
        validate(extra);
    }

    const target = first.Resize(lines.length, 1);
    const merged = first.MergeCells;
    const format = first.NumberFormat, wrap = first.WrapText;
    const horizontal = first.HorizontalAlignment, vertical = first.VerticalAlignment;
    const events = app.EnableEvents, screen = app.ScreenUpdating, alerts = app.DisplayAlerts;
    try {
        app.EnableEvents = false;
        app.ScreenUpdating = false;
        app.DisplayAlerts = false;
        if (merged) source.UnMerge();
        target.Value2 = lines.map(line => [line ? Table.literal(line) : null]);
        const values = Table.valuesIn(target);
        const mismatch = lines.findIndex((line, i) => values[i][0] !== (line || null));
        if (mismatch !== -1) throw new Error(`WPS 未能完整保留第 ${mismatch + 1} 行的文本。`);
        if (target.HasFormula !== false) throw new Error("部分文本被 WPS 识别为公式。");
        target.NumberFormat = "@";
        target.WrapText = false;
        target.HorizontalAlignment = -4131; // xlLeft
        target.VerticalAlignment = -4107; // xlBottom
    } catch (error) {
        // The only content in the pre-checked area was the original text.
        if (first.MergeCells === false) {
            first.Value2 = Table.literal(original);
            Table.box(sheet, first.Row + 1, first.Column, lines.length - 1).ClearContents();
            if (merged) source.Merge(false);
            first.NumberFormat = format;
            first.WrapText = wrap;
            first.HorizontalAlignment = horizontal;
            first.VerticalAlignment = vertical;
        }
        throw new Error("未能完成拆分成行。\n" + error.message);
    } finally {
        app.DisplayAlerts = alerts;
        app.ScreenUpdating = screen;
        app.EnableEvents = events;
    }
}
