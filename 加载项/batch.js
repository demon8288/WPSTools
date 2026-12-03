"use strict";

const BatchNames = (() => {
    function selectNames(app) {
        const sheet = app.ActiveSheet;
        const areas = app.Selection?.Areas;
        if (!sheet || sheet.Type !== -4167 || !areas || !areas.Count) {
            throw new Error("请先选中存放名称的单元格。");
        }
        const used = sheet.UsedRange;
        const lastUsedRow = used.Row + used.Rows.Count - 1;
        const lastUsedColumn = used.Column + used.Columns.Count - 1;
        const seen = new Set();
        const entries = [];
        for (let index = 1; index <= areas.Count; index++) {
            const area = areas.Item(index);
            const top = Math.max(area.Row, used.Row);
            const left = Math.max(area.Column, used.Column);
            const bottom = Math.min(area.Row + area.Rows.Count - 1, lastUsedRow);
            const right = Math.min(area.Column + area.Columns.Count - 1, lastUsedColumn);
            if (top > bottom || left > right) continue;
            const width = right - left + 1;
            const rowsAtOnce = Math.max(1, Math.floor(65536 / width));
            for (let start = top; start <= bottom; start += rowsAtOnce) {
                const batch = Table.box(sheet, start, left, Math.min(rowsAtOnce, bottom - start + 1), width);
                const values = Table.valuesIn(batch);
                values.forEach((row, rowIndex) => row.forEach((value, columnIndex) => {
                    if (value == null || value === "") return;
                    const cell = batch.Cells.Item(rowIndex + 1, columnIndex + 1);
                    const address = cell.Address(false, false);
                    if (seen.has(address)) return;
                    seen.add(address);
                    const displayed = typeof value === "number" ? cell.Text : "";
                    const name = displayed && !/^#+$/.test(displayed)
                        ? displayed
                        : typeof value === "boolean" ? String(value).toUpperCase() : String(value);
                    entries.push({ address, name });
                }));
            }
        }
        if (!entries.length) throw new Error("选区里没有可用于命名的内容。");
        return entries;
    }

    function runBatch(entries, validate, create) {
        const failures = [];
        const created = [];
        const taken = new Set();
        for (const entry of entries) {
            try {
                const name = validate(entry.name);
                const key = name.toLowerCase();
                if (taken.has(key)) throw new Error("选区内名称重复。");
                create(name);
                taken.add(key);
                created.push(name);
            } catch (error) {
                failures.push({ ...entry, reason: error.message || String(error) });
            }
        }
        return { created, failures };
    }

    function fileName(name) {
        if (!name.trim()) throw new Error("名称只有空格。");
        if (/[<>:"/\\|?*\u0000-\u001f]/.test(name)) {
            throw new Error('文件名包含 Windows 不允许的字符，如 < > : " / \\ | ? *。');
        }
        if (/^ |[ .]$/.test(name)) throw new Error("文件名开头不能是空格，末尾不能是空格或句点。");
        if (/^(CON|PRN|AUX|NUL|COM[1-9¹²³]|LPT[1-9¹²³]) *(?:\.|$)/i.test(name)) {
            throw new Error("该名称是 Windows 保留名。");
        }
        if (/^\.xlsx$/i.test(name)) throw new Error("请填写文件主名。");
        const file = /\.xlsx$/i.test(name) ? name : name + ".xlsx";
        if (file.length > 255) throw new Error("文件名超过 255 个字符。");
        return file;
    }

    function sheetName(name) {
        if (!name.trim()) throw new Error("名称只有空格。");
        if (name.length > 31) throw new Error("工作表名称最多 31 个字符。");
        if (/[\\/:*?\[\]\u0000-\u001f]/.test(name)) {
            throw new Error("工作表名称包含不允许的字符，如 \\ / : * ? [ ]。");
        }
        if (/^'|'$/.test(name)) throw new Error("工作表名称不能以英文单引号开头或结尾。");
        return name;
    }

    function createBooks(app, entries, folder) {
        const fs = app.FileSystem;
        const source = app.ActiveWorkbook;
        try {
            return runBatch(entries, fileName, name => {
                const path = Toolbox.join(folder, name);
                if (fs.Exists(path)) throw new Error("保存位置已有同名文件或文件夹。");
                Toolbox.withNewBook(app, book => {
                    book.SaveAs(path, 51);
                    if (!fs.Exists(path) || Table.key(book.Name) !== Table.key(name)) {
                        throw new Error("WPS 未按指定名称保存工作簿。");
                    }
                    book.Close(false);
                });
            });
        } finally {
            if (source) source.Activate();
        }
    }

    function createSheets(app, book, entries) {
        if (book.ProtectStructure) throw new Error("当前工作簿结构受保护，无法添加工作表。");
        const existing = new Set();
        for (let i = 1; i <= book.Sheets.Count; i++) existing.add(Table.key(book.Sheets.Item(i).Name));
        const previous = app.ActiveSheet;
        let last = book.Sheets.Item(book.Sheets.Count);
        const result = runBatch(entries, sheetName, name => {
            const key = Table.key(name);
            if (existing.has(key)) throw new Error("当前工作簿已有同名工作表。");
            const sheet = Toolbox.addAfter(book, last);
            try {
                sheet.Name = name;
                if (sheet.Name !== name) throw new Error("WPS 未接受该工作表名称。");
            } catch (error) {
                Toolbox.withoutAlerts(app, () => sheet.Delete());
                throw error;
            }
            last = sheet;
        });
        if (previous) previous.Activate();
        return result;
    }

    function writeReport(app, headers, rows, title) {
        return Toolbox.withNewBook(app, book => {
            const sheet = book.Worksheets.Item(1);
            sheet.Name = title;
            const limit = Table.MAX_ROWS - 1;
            for (let offset = 0; offset < Math.max(1, rows.length); offset += limit) {
                const page = offset === 0 ? sheet : Toolbox.addAfter(book, book.Worksheets.Item(book.Worksheets.Count));
                if (offset) page.Name = title + " " + (offset / limit + 1);
                Table.writeHeaders(page, headers);
                const end = Math.min(offset + limit, rows.length);
                for (let i = offset; i < end; i += 4096) {
                    const data = rows.slice(i, Math.min(i + 4096, end)).map(row => row.map(Table.literal));
                    Table.writeValues(Table.box(page, i - offset + 2, 1, data.length, headers.length), data);
                }
                Table.fit(page);
            }
            sheet.Activate();
            return book;
        });
    }

    function failureReport(app, failures) {
        return writeReport(app, ["来源单元格", "名称", "未创建原因"],
            failures.map(item => [item.address, item.name, item.reason]), "未创建清单");
    }

    function listFolder(app, folder) {
        const fs = app.FileSystem;
        const order = new Intl.Collator("zh-CN", { numeric: true });
        const names = fs.readdirSync(folder).filter(name => {
            if (name === "." || name === "..") return false;
            const path = Toolbox.join(folder, name);
            // WPS returns plain names. A trailing separator is valid only for a directory.
            return fs.Exists(path) && !fs.Exists(path + "\\");
        });
        const rows = names.sort(order.compare).map(name => {
            const dot = name.lastIndexOf(".");
            return dot > 0 ? [name.slice(0, dot), name.slice(dot)] : [name, ""];
        });
        writeReport(app, ["文件名", "后缀名"], rows, "文件清单");
        return rows.length;
    }

    return { selectNames, createBooks, createSheets, listFolder, failureReport };
})();
