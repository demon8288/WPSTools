"use strict";

const SheetNavigation = (() => {
    const markerName = "_ChageWpsWorksheetCatalog";
    const title = "工作表目录";
    const returnText = "返回目录";
    const visibleTip = "查哥工具箱：跳转到工作表";
    const hiddenTip = "查哥工具箱：显示并打开隐藏工作表";
    const returnTip = "查哥工具箱：返回工作表目录";

    function address(sheet, cell) {
        return "'" + sheet.Name.replace(/'/g, "''") + "'!" + cell;
    }

    function marker(book) {
        try {
            return book.Names.Item(markerName);
        } catch {
            return null;
        }
    }

    function catalogSheet(book) {
        try {
            const sheet = marker(book)?.RefersToRange?.Worksheet;
            return sheet && sheet.Parent.FullName === book.FullName ? sheet : null;
        } catch {
            return null;
        }
    }

    function managedAnchors(sheet, tips, inArea) {
        const links = new Map();
        const all = sheet.Hyperlinks;
        for (let i = 1; i <= all.Count; i++) {
            const link = all.Item(i);
            if (!tips.includes(link.ScreenTip) || link.Address) continue;
            const anchor = link.Range;
            if (anchor && inArea(anchor) && !anchor.HasFormula && anchor.Value2 === link.TextToDisplay) {
                links.set(anchor.Address(), { link, anchor });
            }
        }
        return links;
    }

    function available(cell) {
        const value = cell.Value2;
        return (value == null || value === "") && !cell.HasFormula && !cell.Hyperlinks.Count;
    }

    function emptyManagedCell({ link, anchor }) {
        link.Delete();
        anchor.ClearContents();
    }

    function createCatalog(book) {
        if (book.ProtectStructure) throw new Error("当前工作簿结构受保护，无法生成目录。");
        const taken = new Set();
        for (let i = 1; i <= book.Sheets.Count; i++) taken.add(Table.key(book.Sheets.Item(i).Name));
        const sheet = book.Worksheets.Add(book.Sheets.Item(1));
        sheet.Name = Table.nameFor(title, taken, false);
        const reference = "=" + address(sheet, "$A$1");
        const existing = marker(book);
        if (existing) existing.RefersTo = reference;
        else book.Names.Add(markerName, reference, false);
        Table.writeHeaders(sheet, [title]);
        return sheet;
    }

    function buildCatalog(book) {
        let catalog = catalogSheet(book);
        const targets = Toolbox.worksheets(book).filter(sheet => sheet.Name !== catalog?.Name);
        if (!targets.length) throw new Error("当前工作簿没有可生成目录的工作表。");
        if (targets.length + 1 > Table.MAX_ROWS) throw new Error("工作表数量超出目录容量。");
        if (!catalog) catalog = createCatalog(book);
        if (catalog.ProtectContents) throw new Error("目录页受保护，无法更新。");
        if (catalog.Index !== 1 || !Toolbox.isVisible(catalog)) {
            if (book.ProtectStructure) throw new Error("工作簿结构受保护，无法将目录页放到最前面。");
            if (!Toolbox.isVisible(catalog)) catalog.Visible = -1;
            if (catalog.Index !== 1) catalog.Move(book.Sheets.Item(1));
        }
        const existing = managedAnchors(catalog, [visibleTip, hiddenTip], cell => cell.Column === 1 && cell.Row > 1);
        const planned = targets.map((sheet, index) => {
            const row = index + 2;
            const cell = catalog.Cells.Item(row, 1);
            const key = cell.Address();
            if (cell.MergeCells || (!existing.has(key) && !available(cell))) {
                throw new Error(`目录页 ${key} 有原有内容或合并单元格，请先将其移到其他位置。`);
            }
            const hidden = !Toolbox.isVisible(sheet);
            return { key, cell, sheet, hidden, destination: hidden ? address(catalog, "$A$" + row) : address(sheet, "$A$1") };
        });
        for (const item of planned) {
            const old = existing.get(item.key);
            const tip = item.hidden ? hiddenTip : visibleTip;
            if (old) {
                old.link.SubAddress = item.destination;
                old.link.ScreenTip = tip;
                old.link.TextToDisplay = item.sheet.Name;
                existing.delete(item.key);
            } else {
                catalog.Hyperlinks.Add(item.cell, "", item.destination, tip, item.sheet.Name);
            }
        }
        for (const old of existing.values()) emptyManagedCell(old);
        catalog.Columns.Item(1).ColumnWidth = 40;
        catalog.Activate();
        catalog.Range("A1").Select();
        return { catalog, entries: targets.length, hidden: planned.filter(item => item.hidden).length };
    }

    function lastContentColumn(sheet, previous) {
        const used = sheet.UsedRange;
        if (used.Row > 1) return 0;
        const firstRow = Table.box(sheet, 1, used.Column, 1, used.Columns.Count);
        let after = firstRow.Cells.Item(1, 1);
        const visited = new Set();
        for (;;) {
            const cell = firstRow.Find("*", after, -4123, 2, 2, 2, false, false, false);
            if (!cell || visited.has(cell.Column)) return 0;
            if (!previous.has(cell.Address())) {
                return cell.MergeCells ? cell.MergeArea.Column + cell.MergeArea.Columns.Count - 1 : cell.Column;
            }
            visited.add(cell.Column);
            after = cell;
        }
    }

    function appendReturn(sheet, catalog) {
        const previous = managedAnchors(sheet, [returnTip],
            cell => cell.Row === 1 && cell.Value2 === returnText);
        let column = lastContentColumn(sheet, previous) + 1;
        while (column <= sheet.Columns.Count) {
            const cell = sheet.Cells.Item(1, column);
            const coordinate = cell.Address();
            if (cell.MergeCells) {
                column = cell.MergeArea.Column + cell.MergeArea.Columns.Count;
                continue;
            }
            const old = previous.get(coordinate);
            if (old || available(cell)) {
                const destination = address(catalog, "$A$1");
                if (old) {
                    old.link.SubAddress = destination;
                    previous.delete(coordinate);
                } else {
                    sheet.Hyperlinks.Add(cell, "", destination, returnTip, returnText);
                }
                for (const item of previous.values()) emptyManagedCell(item);
                return;
            }
            column++;
        }
        throw new Error("首行末尾没有可用单元格。");
    }

    function addReturnLinks(book) {
        const existing = catalogSheet(book);
        const catalog = existing && Toolbox.isVisible(existing) && existing.Index === 1
            ? existing
            : buildCatalog(book).catalog;
        const targets = Toolbox.worksheets(book).filter(sheet => sheet.Name !== catalog.Name);
        const failures = [];
        for (const sheet of targets) {
            try {
                appendReturn(sheet, catalog);
            } catch (error) {
                failures.push(`「${sheet.Name}」${error.message}`);
            }
        }
        return { linked: targets.length - failures.length, failures };
    }

    function followHidden(source, hyperlink) {
        if (!hyperlink || hyperlink.ScreenTip !== hiddenTip || hyperlink.Address) return;
        const book = source.Parent;
        if (catalogSheet(book)?.Name !== source.Name) return;
        const target = Toolbox.worksheets(book).find(sheet => sheet.Name === hyperlink.TextToDisplay);
        if (!target) throw new Error("找不到目标工作表。请重新生成工作表目录。");
        if (!Toolbox.isVisible(target)) {
            if (book.ProtectStructure) throw new Error("工作簿结构受保护，无法显示该隐藏表。");
            target.Visible = -1;
        }
        target.Activate();
        target.Range("A1").Select();
    }

    return { buildCatalog, addReturnLinks, followHidden };
})();
