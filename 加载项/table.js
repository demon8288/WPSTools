"use strict";

const Table = (() => {
    const MAX_ROWS = 1048576;
    const MAX_COLS = 16384;
    const key = value => value.toUpperCase();
    const isEmpty = value => value == null || value === "";
    const box = (sheet, row, col, rows = 1, cols = 1) =>
        sheet.Cells.Item(row, col).Resize(rows, cols);

    function matrix(value, rows, cols) {
        if (!Array.isArray(value)) return [[value]];
        if (Array.isArray(value[0])) return value;
        if (rows === 1) return [value];
        if (cols === 1) return value.map(cell => [cell]);
        return value;
    }

    function findRange(sheet, headerRow) {
        const used = sheet.UsedRange;
        const rowEnd = used.Row + used.Rows.Count - 1;
        if (headerRow > rowEnd) return null;
        const area = box(sheet, headerRow, used.Column, rowEnd - headerRow + 1, used.Columns.Count);
        // xlFormulas, xlPart, xlByRows/xlByColumns, xlPrevious/xlNext.
        function find(order, direction) {
            const after = direction === 1
                ? area.Cells.Item(area.Rows.Count, area.Columns.Count)
                : area.Cells.Item(1, 1);
            return area.Find("*", after, -4123, 2, order, direction, false, false, false);
        }
        const last = find(1, 2);
        if (!last) return null;
        const left = find(2, 1).Column;
        const right = find(2, 2).Column;
        return box(sheet, headerRow, left, last.Row - headerRow + 1, right - left + 1);
    }

    function selectedRange(app) {
        const sheet = app.ActiveSheet;
        const selection = app.Selection;
        if (!sheet || sheet.Type !== -4167 || !selection?.Areas || selection.Areas.Count !== 1) {
            throw new Error("请点选明细区的单元格，或选中一块含表头的连续区域。");
        }
        const rows = selection.Rows.Count;
        const cols = selection.Columns.Count;
        if (rows * cols > 1 && rows < sheet.Rows.Count && cols < sheet.Columns.Count) {
            return selection;
        }
        const cell = app.ActiveCell;
        const table = cell.ListObject;
        if (!table) return cell.CurrentRegion;
        if (!table.ShowHeaders) throw new Error("请先显示表格的标题行。");
        return table.HeaderRowRange.Resize(table.ListRows.Count + 1, table.ListColumns.Count);
    }

    function readFormats(range, column, start, count, output) {
        const format = range.Cells.Item(start + 1, column + 1).Resize(count, 1).NumberFormat;
        if (format || count === 1) {
            output.fill(format || "General", start, start + count);
            return;
        }
        const half = Math.floor(count / 2);
        readFormats(range, column, start, half, output);
        readFormats(range, column, start + half, count - half, output);
    }

    function valuesIn(range) {
        const rows = range.Rows.Count;
        const cols = range.Columns.Count;
        const values = matrix(range.Value2, rows, cols);
        if (values.length !== rows || values.some(row => !row || row.length !== cols)) {
            throw new Error("WPS 返回的单元格区域尺寸不一致，请缩小选区后重试。");
        }
        return values;
    }

    function read(range) {
        const values = valuesIn(range);
        const rows = values.length;
        const sheet = range.Worksheet;
        const seen = new Set();
        applyErrorLabels(range, values);
        const fields = values[0].map((value, column) => {
            const label = isEmpty(value) ? "" : String(value).trim();
            if (!label || seen.has(key(label))) {
                throw new Error(`「${sheet.Name}」的表头 ${range.Cells.Item(1, column + 1).Address(false, false)} 为空或重复，请核对表头行。`);
            }
            seen.add(key(label));
            return label;
        });
        const records = [];
        for (let i = 1; i < rows; i++) {
            if (values[i].some(value => !isEmpty(value))) records.push(i);
        }
        const formats = fields.map((_, column) => {
            if (!records.length) return "General";
            const format = range.Cells.Item(2, column + 1).Resize(rows - 1, 1).NumberFormat;
            if (format) return format;
            const mixed = new Array(rows);
            readFormats(range, column, 1, rows - 1, mixed);
            return mixed;
        });
        return {
            sheet: sheet.Name, address: range.Address(false, false), date1904: Boolean(sheet.Parent.Date1904),
            fields, formats, values, records
        };
    }

    function applyErrorLabels(range, values) {
        if (!values.some(row => row.some(value => value == null))) return;
        // WPS exposes error cells as null in Value2. Preserve the visible error as text.
        for (const cellType of [2, -4123]) {
            let errors;
            try {
                errors = range.SpecialCells(cellType, 16);
            } catch {
                continue;
            }
            if (!errors) continue;
            const areas = errors.Areas;
            for (let i = 1; i <= areas.Count; i++) {
                const area = areas.Item(i);
                for (let r = 0; r < area.Rows.Count; r++) {
                    for (let c = 0; c < area.Columns.Count; c++) {
                        const row = area.Row - range.Row + r;
                        const col = area.Column - range.Column + c;
                        if (values[row] && col >= 0 && col < values[row].length && values[row][col] == null) {
                            values[row][col] = area.Cells.Item(r + 1, c + 1).Text;
                        }
                    }
                }
            }
        }
    }

    function formatAt(data, col, row) {
        const format = data.formats[col];
        return typeof format === "string" ? format : format[row];
    }

    function literal(value) {
        // A leading apostrophe makes values such as 00123 and =A1 stay text in WPS.
        return typeof value === "string" && value ? "'" + value : value ?? "";
    }

    function writeValues(region, values) {
        region.Value2 = values.length === 1 && values[0].length === 1 ? values[0][0] : values;
    }

    function writeHeaders(sheet, fields) {
        const range = box(sheet, 1, 1, 1, fields.length);
        writeValues(range, [fields.map(literal)]);
        range.Interior.Color = 0x4B6A19;
        range.Font.Color = 0xFFFFFF;
        range.Font.Bold = true;
        range.RowHeight = 24;
    }

    function calendarFormat(format) {
        const tokens = format.replace(/\\.|"[^"]*"|\[[^\]]*\]/g, "").toLowerCase();
        return /[yd]/.test(tokens) || (tokens.includes("m") && !/[hs]/.test(tokens));
    }

    function writeRows(sheet, start, data, records, map, {
        details = [], detailsAtEnd = false, date1904 = data.date1904
    } = {}) {
        if (!records.length) return;
        const width = map.length + details.length;
        const chunk = Math.max(1, Math.min(4096, Math.floor(65536 / width)));
        const shift = date1904 === data.date1904 ? 0 : date1904 ? -1462 : 1462;
        const labels = details.map(literal);
        const offset = detailsAtEnd ? 0 : details.length;
        for (let i = 0; i < records.length; i += chunk) {
            const matrix = records.slice(i, i + chunk).map(row => {
                const values = map.map(column => {
                    if (column === -1) return "";
                    const value = data.values[row][column];
                    if (shift && typeof value === "number" && calendarFormat(formatAt(data, column, row))) {
                        return value + shift;
                    }
                    return literal(value);
                });
                return detailsAtEnd ? values.concat(labels) : labels.concat(values);
            });
            writeValues(box(sheet, start + i, 1, matrix.length, width), matrix);
        }
        for (const [index, column] of map.entries()) {
            if (column === -1) continue;
            const uniform = typeof data.formats[column] === "string";
            for (let i = 0; i < records.length;) {
                const format = formatAt(data, column, records[i]);
                let end = uniform ? records.length : i + 1;
                while (end < records.length && formatAt(data, column, records[end]) === format) end++;
                if (format && !/^general$/i.test(format)) {
                    box(sheet, start + i, offset + index + 1, end - i, 1).NumberFormat = format;
                }
                i = end;
            }
        }
    }

    function fit(sheet) {
        const used = sheet.UsedRange;
        used.Columns.AutoFit();
        for (let i = 1; i <= used.Columns.Count; i++) {
            const column = used.Columns.Item(i);
            if (column.ColumnWidth > 62) column.ColumnWidth = 62;
        }
    }

    function nameFor(label, taken, file) {
        let base = label.replace(/[\\/:*?\[\]"<>|\u0000-\u001f]/g, "_").trim();
        base = base.replace(/^[.' ]+|[.' ]+$/g, "") || "分组";
        if (file && /^(CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³])(?:\.|$)/i.test(base)) base = "_" + base;
        for (let i = 1; ; i++) {
            const suffix = i === 1 ? "" : ` (${i})`;
            const limit = (file ? 70 : 31) - suffix.length;
            const head = base.slice(0, limit).replace(/[\uD800-\uDBFF]$/, "").replace(/[.' ]+$/g, "");
            const candidate = head + suffix;
            if (!taken.has(key(candidate))) {
                taken.add(key(candidate));
                return candidate;
            }
        }
    }

    function groups(data, field, file) {
        const grouped = new Map();
        const taken = new Set(["HISTORY", "历史记录"]);
        for (const row of data.records) {
            const value = data.values[row][field];
            const blank = value == null || (typeof value === "string" && !value.trim());
            const id = blank ? "" : typeof value + "|" + String(value);
            if (!grouped.has(id)) {
                const label = blank ? "（空白）" : String(value);
                grouped.set(id, { label, name: nameFor(blank ? "未填写" : label, taken, file), rows: [] });
            }
            grouped.get(id).rows.push(row);
        }
        if (!grouped.size) throw new Error("表头下面没有可拆分的记录。");
        return Array.from(grouped.values());
    }

    function indexByName(fields) {
        return new Map(fields.map((field, index) => [key(field), index]));
    }

    function uniqueHeader(name, taken) {
        let candidate = name;
        for (let i = 2; taken.has(key(candidate)); i++) candidate = `${name} (${i})`;
        taken.add(key(candidate));
        return candidate;
    }

    return { MAX_ROWS, MAX_COLS, box, findRange, selectedRange, valuesIn, read, writeValues, writeHeaders,
        writeRows, fit, groups, indexByName, key, literal, uniqueHeader, nameFor };
})();
