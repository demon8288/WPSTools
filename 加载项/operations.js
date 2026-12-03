"use strict";

const Toolbox = (() => {
    function worksheets(book) {
        return Array.from({ length: book.Worksheets.Count }, (_, index) => book.Worksheets.Item(index + 1))
            .filter(sheet => sheet.Type === -4167);
    }

    function isVisible(sheet) {
        const visibility = sheet.Visible;
        return visibility === -1 || visibility === 1 || visibility === true;
    }

    function addAfter(book, sheet) {
        return book.Worksheets.Add(undefined, sheet);
    }

    function withoutAlerts(app, action) {
        const previous = app.DisplayAlerts;
        try {
            app.DisplayAlerts = false;
            return action();
        } finally {
            app.DisplayAlerts = previous;
        }
    }

    function withNewBook(app, create) {
        const previous = app.ActiveWorkbook;
        const screenUpdating = app.ScreenUpdating;
        const events = app.EnableEvents;
        const book = app.Workbooks.Add(-4167);
        try {
            app.ScreenUpdating = false;
            app.EnableEvents = false;
            return create(book);
        } catch (error) {
            book.Close(false);
            if (previous) previous.Activate();
            throw error;
        } finally {
            app.EnableEvents = events;
            app.ScreenUpdating = screenUpdating;
        }
    }

    function headerRow(value) {
        const row = Number(value);
        if (!Number.isInteger(row) || row < 1 || row > Table.MAX_ROWS) {
            throw new Error("请输入有效的表头行号。");
        }
        return row;
    }

    function rangeData(sheet, header, skipEmpty) {
        const range = Table.findRange(sheet, header);
        if (range) return Table.read(range);
        if (skipEmpty) return null;
        throw new Error(`「${sheet.Name}」在所选表头行及以下没有数据。`);
    }

    function mergeCurrent(app, source, names, header) {
        if (!names.length) throw new Error("请至少勾选一张工作表。");
        const row = headerRow(header);
        const data = names.map(name => rangeData(source.Worksheets.Item(name), row, false));
        const fields = data[0].fields;
        const byName = Table.indexByName(fields);
        const maps = data.map(item => {
            const columns = Table.indexByName(item.fields);
            const missing = fields.filter(name => !columns.has(Table.key(name)));
            const extra = item.fields.filter(name => !byName.has(Table.key(name)));
            if (missing.length || extra.length) {
                throw new Error(`「${item.sheet}」的字段与首张表不一致。\n缺少：${missing.join("、") || "无"}\n多出：${extra.join("、") || "无"}`);
            }
            return fields.map(name => columns.get(Table.key(name)));
        });
        const rows = data.reduce((sum, item) => sum + item.records.length, 0);
        if (rows >= Table.MAX_ROWS || fields.length >= Table.MAX_COLS || names.length + 2 > Table.MAX_ROWS) {
            throw new Error("合并结果超出单张工作表容量。");
        }
        return withNewBook(app, book => {
            book.Date1904 = data[0].date1904;
            const output = book.Worksheets.Item(1);
            output.Name = "汇总明细";
            const audit = addAfter(book, output);
            audit.Name = "行数核对";
            const sourceName = Table.uniqueHeader("来源工作表", new Set(byName.keys()));
            Table.writeHeaders(output, [...fields, sourceName]);
            Table.writeHeaders(audit, ["来源工作表", "有效记录数"]);
            let nextRow = 2;
            data.forEach((item, index) => {
                Table.writeRows(output, nextRow, item, item.records, maps[index], {
                    details: [item.sheet], detailsAtEnd: true
                });
                nextRow += item.records.length;
            });
            const auditRows = data.map(item => [Table.literal(item.sheet), item.records.length]);
            auditRows.push(["合计", rows]);
            Table.writeValues(Table.box(audit, 2, 1, auditRows.length, 2), auditRows);
            Table.fit(output);
            Table.fit(audit);
            output.Activate();
            return { book, rows, sheets: data.length };
        });
    }

    const pathKey = path => String(path).replace(/\//g, "\\").toLowerCase();
    const baseName = path => String(path).split(/[\\/]/).pop();
    const join = (path, name) => String(path).replace(/[\\/]+$/, "") + "\\" + name;
    const token = () => Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 10);

    function openReadOnly(app, path) {
        const previous = app.AutomationSecurity;
        // In personal WPS some builds do not expose VBA or its automation setting.
        if (typeof previous !== "number" && !/\.xlsx$/i.test(path)) {
            throw new Error("当前 WPS 无法设置宏安全模式。请先将源文件另存为 .xlsx 副本。");
        }
        try {
            if (typeof previous === "number") {
                app.AutomationSecurity = 3;
                if (app.AutomationSecurity !== 3 && !/\.xlsx$/i.test(path)) {
                    throw new Error("当前 WPS 无法在禁用宏的情况下打开该格式。请使用 .xlsx 副本。");
                }
            }
            const book = app.Workbooks.Open(path, 0, true, undefined, undefined, undefined, true,
                undefined, undefined, undefined, false, undefined, false);
            if (!book) throw new Error("WPS 未能打开该工作簿。");
            return book;
        } finally {
            if (typeof previous === "number") app.AutomationSecurity = previous;
        }
    }

    function visitInput(app, path, action) {
        const openBooks = app.Workbooks;
        for (let i = 1; i <= openBooks.Count; i++) {
            const book = openBooks.Item(i);
            if (pathKey(book.FullName) === pathKey(path)) return action(book);
            if (Table.key(book.Name) === Table.key(baseName(path))) {
                throw new Error("WPS 已打开同名文件，且路径不同或使用了云文档路径。请先保存并关闭该文件。");
            }
        }
        const book = openReadOnly(app, path);
        try {
            return action(book);
        } finally {
            book.Close(false);
        }
    }

    function copySheets(app, source, anchor) {
        const sheets = worksheets(source);
        let disposable;
        let snapshot;
        let stripped;
        const fs = app.FileSystem;
        try {
            let input = source;
            if (source.HasVBProject || source.Sheets.Count !== sheets.length) {
                snapshot = join(app.Env.GetTempPath(), "Chage-" + token() + "." + source.Name.split(".").pop());
                source.SaveCopyAs(snapshot);
                disposable = openReadOnly(app, snapshot);
                input = disposable;
            }
            if (input.HasVBProject) {
                stripped = join(app.Env.GetTempPath(), "Chage-" + token() + ".xlsx");
                withoutAlerts(app, () => input.SaveAs(stripped, 51));
                disposable.Close(false);
                disposable = openReadOnly(app, stripped);
                input = disposable;
                if (input.HasVBProject) throw new Error("WPS 未能生成不含 VBA 的工作表副本。");
            }
            if (input.Sheets.Count !== sheets.length) {
                if (input.ProtectStructure) throw new Error("工作簿结构受保护，无法提取普通工作表。");
                withoutAlerts(app, () => {
                    for (let i = input.Sheets.Count; i >= 1; i--) {
                        const sheet = input.Sheets.Item(i);
                        if (sheet.Type !== -4167) sheet.Delete();
                    }
                });
            }
            const inputSheets = worksheets(input);
            const index = anchor.Index;
            // WPS can copy hidden sheets with the group and retains intra-workbook formulas.
            if (inputSheets.length === 1) inputSheets[0].Copy(anchor);
            else input.Sheets.Copy(anchor);
            if (anchor.Index - index !== inputSheets.length) {
                throw new Error("WPS 返回的工作表数量与源文件不一致。");
            }
        } finally {
            if (disposable) disposable.Close(false);
            for (const path of [snapshot, stripped]) {
                if (path && fs.Exists(path)) fs.Remove(path);
            }
        }
    }

    function mergeBooks(app, paths, keepSheets, header) {
        paths = Array.from(new Map(paths.map(path => [pathKey(path), path])).values());
        if (!paths.length) throw new Error("请先添加要处理的工作簿。");
        if (!keepSheets) header = headerRow(header);
        const counts = new Map();
        for (const path of paths) {
            const name = pathKey(baseName(path));
            counts.set(name, (counts.get(name) || 0) + 1);
        }
        return withNewBook(app, book => {
            const output = book.Worksheets.Item(1);
            output.Name = keepSheets ? "Chage_" + token() : "汇总明细";
            const fields = new Set();
            const columns = new Set();
            let firstDateSystem;
            let rows = 0, sheets = 0, empty = 0;
            for (const path of paths) {
                try {
                    visitInput(app, path, input => {
                        const date1904 = Boolean(input.Date1904);
                        if (firstDateSystem === undefined) {
                            firstDateSystem = date1904;
                            book.Date1904 = date1904;
                        }
                        const tabs = worksheets(input);
                        sheets += tabs.length;
                        if (!tabs.length) return;
                        if (keepSheets) {
                            if (date1904 !== firstDateSystem) throw new Error("所选文件使用了不同的日期系统。请统一日期系统后再保留原表合并。");
                            copySheets(app, input, output);
                            return;
                        }
                        const name = baseName(path);
                        const label = counts.get(pathKey(name)) > 1 ? path : name;
                        for (const sheet of tabs) {
                            const data = rangeData(sheet, header, true);
                            if (!data) {
                                empty++;
                                continue;
                            }
                            for (const field of data.fields) {
                                if (columns.has(Table.key(field))) continue;
                                columns.add(Table.key(field));
                                fields.add(field);
                            }
                            if (fields.size > Table.MAX_COLS - 2 || rows + data.records.length >= Table.MAX_ROWS) {
                                throw new Error("合并结果超出单张工作表容量。");
                            }
                            const index = Table.indexByName(data.fields);
                            const map = Array.from(fields, field => index.get(Table.key(field)) ?? -1);
                            Table.writeRows(output, rows + 2, data, data.records, map, {
                                details: [label, sheet.Name], date1904: firstDateSystem
                            });
                            rows += data.records.length;
                        }
                    });
                } catch (error) {
                    throw new Error(path + "\n" + error.message);
                }
            }
            if (!sheets) throw new Error("所选工作簿中没有普通工作表。");
            if (keepSheets) {
                book.Activate();
                const first = worksheets(book).find(sheet => sheet.Index !== output.Index && isVisible(sheet));
                if (!first) throw new Error("复制后没有可见工作表。");
                first.Activate();
                withoutAlerts(app, () => output.Delete());
            } else {
                if (!fields.size) throw new Error("所选表头行及以下全部为空。");
                const first = Table.uniqueHeader("来源工作簿", columns);
                const second = Table.uniqueHeader("来源工作表", columns);
                Table.writeHeaders(output, [first, second, ...fields]);
                Table.fit(output);
                output.Activate();
            }
            return { book, files: paths.length, rows, sheets, empty };
        });
    }

    function writeGroup(sheet, data, group) {
        Table.writeHeaders(sheet, data.fields);
        Table.writeRows(sheet, 2, data, group.rows, data.fields.map((_, index) => index));
        Table.fit(sheet);
    }

    function splitSheets(app, data, groups) {
        return withNewBook(app, book => {
            book.Date1904 = data.date1904;
            let sheet = book.Worksheets.Item(1);
            groups.forEach((group, index) => {
                if (index) sheet = addAfter(book, sheet);
                sheet.Name = group.name;
                writeGroup(sheet, data, group);
            });
            book.Worksheets.Item(1).Activate();
            return book;
        });
    }

    function resultDirectory(fs, parent, prefix) {
        const now = new Date();
        const twoDigits = part => String(part).padStart(2, "0");
        const date = [now.getFullYear(), now.getMonth() + 1, now.getDate()].map(twoDigits).join("");
        const time = [now.getHours(), now.getMinutes(), now.getSeconds()].map(twoDigits).join("");
        const timestamp = date + "_" + time;
        const directory = join(parent, prefix + "_" + timestamp + "_" + token().split("-")[1]);
        if (fs.Exists(directory)) throw new Error("同名结果目录已存在，请重新运行。");
        fs.Mkdir(directory);
        if (!fs.Exists(directory)) throw new Error("无法创建结果目录，请选择有写入权限的位置。");
        return directory;
    }

    function saveSeparateBooks(app, parent, prefix, labelColumn, items, populateBook) {
        const fs = app.FileSystem;
        const directory = resultDirectory(fs, parent, prefix);
        const log = join(directory, "处理清单.txt");
        const clean = value => String(value).replace(/[\t\r\n]+/g, " ");
        const counted = items[0].rows != null;
        const headers = [labelColumn, "文件名", ...(counted ? ["记录数"] : []), "结果"];
        if (!fs.WriteFile(log, "\uFEFF" + headers.join("\t") + "\r\n")) {
            throw new Error("无法在结果目录创建处理清单。\n" + directory);
        }
        const source = app.ActiveWorkbook;
        let successes = 0;
        try {
            for (const item of items) {
                const name = item.name + ".xlsx";
                const path = join(directory, name);
                let status = "成功";
                try {
                    if (fs.Exists(path)) throw new Error("同名文件已存在。");
                    withNewBook(app, book => {
                        populateBook(book, item);
                        withoutAlerts(app, () => book.SaveAs(path, 51));
                        if (!fs.Exists(path)) throw new Error("WPS 未生成文件。");
                        book.Close(false);
                    });
                    successes++;
                } catch (error) {
                    status = "失败：" + clean(error.message);
                }
                const line = [clean(item.label), name, ...(counted ? [item.rows.length] : []), status].join("\t") + "\r\n";
                if (!fs.AppendFile(log, line)) throw new Error("写入处理清单失败。\n" + directory);
            }
        } finally {
            if (source) source.Activate();
        }
        return { directory, successes, failures: items.length - successes };
    }

    function splitFiles(app, data, groups, parent) {
        return saveSeparateBooks(app, parent, "拆分结果", "分组", groups, (book, group) => {
            book.Date1904 = data.date1904;
            const sheet = book.Worksheets.Item(1);
            sheet.Name = "明细";
            writeGroup(sheet, data, group);
        });
    }

    function exportSheets(app, source, parent) {
        const taken = new Set();
        const items = worksheets(source).map(sheet => ({
            sheet, label: sheet.Name, name: Table.nameFor(sheet.Name, taken, true)
        }));
        if (!items.length) throw new Error("当前工作簿没有普通工作表。");
        const date1904 = Boolean(source.Date1904);
        return saveSeparateBooks(app, parent, "工作表导出", "工作表", items, (book, item) => {
            book.Date1904 = date1904;
            const placeholder = book.Worksheets.Item(1);
            placeholder.Name = "Chage_" + token();
            item.sheet.Copy(placeholder);
            if (book.Worksheets.Count !== 2) throw new Error("WPS 未能复制工作表。");
            const copy = book.Worksheets.Item(1);
            if (!isVisible(copy)) copy.Visible = -1;
            if (copy.Name !== item.label) copy.Name = item.label;
            withoutAlerts(app, () => placeholder.Delete());
            copy.Activate();
        });
    }

    return { worksheets, isVisible, mergeCurrent, mergeBooks, splitSheets, splitFiles, exportSheets,
        addAfter, withNewBook, withoutAlerts, join };
})();
