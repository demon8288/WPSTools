"use strict";

// Ignore function names in quoted strings, worksheet names and structured references.
function containsHyperlink(formula) {
    if (typeof formula !== "string" || !/HYPERLINK\(/i.test(formula)) return false;
    let quote = "", brackets = 0;
    for (let i = 0; i < formula.length; i++) {
        const char = formula[i];
        if (brackets) {
            if (char === "'") i++;
            else if (char === "[") brackets++;
            else if (char === "]") brackets--;
        } else if (quote) {
            if (char === quote) {
                if (formula[i + 1] === quote) i++;
                else quote = "";
            }
        } else if (char === "[") brackets++;
        else if (char === '"' || char === "'") quote = char;
        else if ((char === "H" || char === "h") && (!i || !/[\p{L}\p{N}_.\\!]/u.test(formula[i - 1])) &&
            formula.slice(i, i + 10).toUpperCase() === "HYPERLINK(") return true;
    }
    return false;
}

function hyperlinkFormulas(sheet) {
    const used = sheet.UsedRange;
    if (used.HasFormula === false) return [];
    const areas = used.SpecialCells(-4123).Areas; // xlCellTypeFormulas
    const results = [];
    const arrays = new Set();

    function capture(cell) {
        const target = cell.HasArray ? cell.CurrentArray : cell.HasSpill ? cell.SpillingToRange : cell;
        if (target.CountLarge > 1) {
            const address = target.Address();
            if (arrays.has(address)) return;
            arrays.add(address);
        }
        // WPS exposes error values as null. An unprefixed error token writes the error
        // back as a constant, while a quoted string such as '#N/A stays plain text.
        const values = Table.valuesIn(target).map((row, r) => row.map((value, c) => {
            if (value != null) return Table.literal(value);
            const text = target.Cells.Item(r + 1, c + 1).Text;
            if (!text || /^#/.test(text) && !/^#+$/.test(text)) return text || null;
            throw new Error(`无法保留 ${target.Address(false, false)} 的计算结果，本次未作修改。`);
        }));
        results.push({ target, values });
    }

    const count = areas.Count;
    for (let i = 1; i <= count; i++) {
        const area = areas.Item(i);
        const formulas = area.Formula;
        if (!Array.isArray(formulas)) {
            if (containsHyperlink(formulas)) capture(area);
            continue;
        }
        for (let row = 0; row < formulas.length; row++) {
            for (let col = 0; col < formulas[row].length; col++) {
                if (containsHyperlink(formulas[row][col])) capture(area.Cells.Item(row + 1, col + 1));
            }
        }
    }
    return results;
}

function removeHyperlinks(app, confirmFormulas) {
    const sheet = app.ActiveSheet;
    if (sheet?.Type !== -4167) return "请先切换到需要处理的工作表。";
    const name = sheet.Name;
    if (sheet.ProtectContents || sheet.ProtectDrawingObjects) {
        return `工作表「${name}」受保护，请先取消工作表保护后再操作。`;
    }
    // Read every result before changing any dependencies or removing ordinary links.
    const results = hyperlinkFormulas(sheet);
    if (!sheet.Hyperlinks.Count && !results.length) return `工作表「${name}」没有需要去除的超链接。`;
    if (results.length && !confirmFormulas(results.length)) return null;

    const events = app.EnableEvents;
    const fill = results.length && app.AutoCorrect?.AutoFillFormulasInLists;
    try {
        app.EnableEvents = false;
        if (fill) app.AutoCorrect.AutoFillFormulasInLists = false;
        for (const { target, values } of results) {
            Table.writeValues(target, values);
            if (target.HasFormula !== false) throw new Error(`${target.Address(false, false)} 仍含链接公式。`);
        }
        if (sheet.Hyperlinks.Count) {
            // Hyperlink.Delete resets cell formatting in WPS. Use it only for shapes.
            sheet.UsedRange.ClearHyperlinks();
            // A WPS Hyperlinks object retains its old Count after edits. Read it again.
            const links = sheet.Hyperlinks;
            for (let i = links.Count; i > 0; i--) {
                const link = links.Item(i);
                if (link.Type === 1) link.Delete();
                else link.Range.ClearHyperlinks();
            }
            if (sheet.Hyperlinks.Count) throw new Error("仍有链接未去除。");
        }
    } catch (error) {
        throw new Error(`工作表「${name}」未全部处理完成。请核对当前结果后重试。\n${error.message}`);
    } finally {
        try {
            if (fill) app.AutoCorrect.AutoFillFormulasInLists = true;
        } finally {
            app.EnableEvents = events;
        }
    }
    return `已去除工作表「${name}」中的超链接。请按需保存工作簿。`;
}
