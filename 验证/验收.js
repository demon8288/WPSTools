"use strict";

// Run inside a throwaway WPS add-in with table.js and operations.js loaded.
function verifyChageToolbox(app, directory) {
    const results = [];
    const path = name => directory + "\\" + name;
    const file = name => path(name + ".xlsx");
    function verify(label, condition) {
        if (!condition) throw new Error(label);
    }
    function test(label, run) {
        const originalNames = new Set();
        for (let i = 1; i <= app.Workbooks.Count; i++) originalNames.add(app.Workbooks.Item(i).Name);
        try {
            run();
            results.push([label, "通过"]);
        } catch (error) {
            results.push([label, "失败", String(error.stack || error)]);
        } finally {
            for (let i = app.Workbooks.Count; i >= 1; i--) {
                const book = app.Workbooks.Item(i);
                if (!originalNames.has(book.Name)) book.Close(false);
            }
        }
    }

    let first, second;
    try {
        first = app.Workbooks.Add(-4167);
        const sep = first.Worksheets.Item(1);
        sep.Name = "九月培训";
        sep.Range("B1:C4").Value2 = [["工号", "部门"], [123, "行政"], [456, "销售"], [789, "行政"]];
        sep.Range("B2").NumberFormat = "00000";
        sep.Range("B3").NumberFormat = "0000";
        sep.Range("B4").NumberFormat = "00000";
        sep.Range("D2").Value2 = "'=测试文本";
        sep.Range("D1").Value2 = "备注";
        const oct = first.Worksheets.Add(undefined, sep);
        oct.Name = "十月培训";
        oct.Range("A1:C3").Value2 = [["部门", "备注", "工号"], ["销售", "", "'00008"], ["行政", "", 9]];
        oct.Range("C3").NumberFormat = "00000";
        oct.Range("B3").Formula = "='九月培训'!B2+1";
        oct.Visible = 0;
        first.SaveAs(file("培训一"), 51);
        sep.Range("C2").Value2 = "人事";

        second = app.Workbooks.Add(-4167);
        const copyName = second.Worksheets.Item(1);
        copyName.Name = "九月培训";
        copyName.Range("A1:B2").Value2 = [["部门", "日期"], ["研发", 44197]];
        copyName.Range("B2").NumberFormat = "yyyy-mm-dd";
        second.SaveAs(file("培训二"), 51);
        second.Close(false);
        second = null;
        const list = [file("培训一"), file("培训二")];

        test("本地文件选择器配置", () => {
            const picker = app.FileDialog(3);
            picker.AllowMultiSelect = true;
            picker.Filters.Clear();
            picker.Filters.Add("工作簿", "*.xlsx;*.xlsm;*.xlsb;*.xls;*.et");
            verify("工作簿过滤器和多选", picker.Filters.Count === 1 && Boolean(picker.AllowMultiSelect));
            verify("文件夹选择器可用", app.FileDialog(4) != null);
        });

        test("当前簿选表合并", () => {
            const result = Toolbox.mergeCurrent(app, first, [sep.Name, oct.Name], 1);
            const out = result.book.Worksheets.Item("汇总明细");
            verify("字段重排、非 A 列起始及前导零", result.rows === 5 && out.Range("A2").Text === "00123" &&
                out.Range("A3").Text === "0456" && out.Range("A5").Value2 === "00008" && out.Range("B5").Value2 === "销售");
            verify("公式结果及以等号开头的文本", out.Range("C2").Value2 === "=测试文本" && out.Range("C6").Value2 === 124);
            const audit = result.book.Worksheets.Item("行数核对");
            verify("核对行数", audit.Range("B4").Value2 === 5);
            result.book.Close(false);
        });

        test("多簿合为多表", () => {
            const result = Toolbox.mergeBooks(app, list, true);
            verify("同名工作表获得不同名称", result.book.Worksheets.Count === 3);
            const tabs = Toolbox.worksheets(result.book);
            const data = tabs.find(sheet => sheet.Name === sep.Name);
            const hidden = tabs.find(sheet => sheet.Name === oct.Name);
            verify("隐藏状态、版式、未保存值", hidden.Visible === 0 && data.Range("B2").Text === "00123" && data.Range("C2").Value2 === "人事");
            verify("组内公式留在目标簿", hidden.Range("B3").Value2 === 124 && !String(hidden.Range("B3").Formula).includes("["));
            verify("源簿未被保存或更改可见状态", !first.Saved && oct.Visible === 0);
            result.book.Close(false);
        });

        test("多簿合为一表", () => {
            const result = Toolbox.mergeBooks(app, list, false, 1);
            const out = result.book.Worksheets.Item(1);
            verify("来源标签、字段并集、缺字段留空", result.rows === 6 && out.Range("A7").Value2 === "培训二.xlsx" &&
                out.Range("B7").Value2 === "九月培训" && out.Range("C7").Text === "" && out.Range("F7").Text === "2021-01-01");
            verify("合并前仍打开的源工作簿未保存", !first.Saved && first.Worksheets.Item(1).Range("C2").Value2 === "人事");
            result.book.Close(false);
        });

        first.Activate();
        sep.Activate();
        const data = Table.read(sep.Range("B1:D4"));
        test("按列拆成工作表", () => {
            const groups = Table.groups(data, 1, false);
            const result = Toolbox.splitSheets(app, data, groups);
            verify("按首见顺序输出、文本和数字格式正确", result.Worksheets.Count === 3 &&
                result.Worksheets.Item(1).Name === "人事" && result.Worksheets.Item("行政").Range("A2").Text === "00789");
            result.Close(false);
        });

        test("按列拆成工作簿", () => {
            const groups = Table.groups(data, 1, true);
            const result = Toolbox.splitFiles(app, data, groups, directory);
            const sample = result.directory + "\\人事.xlsx";
            verify("写出三个独立文件和处理清单", result.successes === 3 && result.failures === 0 &&
                app.FileSystem.Exists(sample) && app.FileSystem.Exists(result.directory + "\\处理清单.txt"));
            const readback = app.Workbooks.Open(sample, 0, true);
            verify("保存后的工号和明细", readback.Worksheets.Item(1).Range("A2").Text === "00123" &&
                readback.Worksheets.Item(1).Range("B2").Value2 === "人事");
            readback.Close(false);
        });

        test("逐表保存为工作簿", () => {
            const result = Toolbox.exportSheets(app, first, directory);
            verify("可见表和隐藏表各导出一个文件", result.successes === 2 && result.failures === 0);
            for (const name of [sep.Name, oct.Name]) {
                const output = app.Workbooks.Open(result.directory + "\\" + name + ".xlsx", 0, true);
                try {
                    const sheet = output.Worksheets.Item(1);
                    verify("只包含一张同名可见表", output.Sheets.Count === 1 && sheet.Name === name && Toolbox.isVisible(sheet));
                    if (name === sep.Name) {
                        verify("保留未保存的源数据及工号格式", sheet.Range("C2").Value2 === "人事" &&
                            sheet.Range("B2").Text === "00123");
                    }
                } finally {
                    output.Close(false);
                }
            }
            verify("保留源文件的未保存状态及隐藏状态", oct.Visible === 0 && !first.Saved);
        });

        test("生成工作表目录和表内跳转", () => {
            const book = app.Workbooks.Add(-4167);
            const existing = book.Worksheets.Item(1);
            existing.Name = "工作表目录";
            existing.Range("A1").Value2 = "原有目录";
            const target = book.Worksheets.Add(undefined, existing);
            target.Name = "一月'明细";
            const hidden = book.Worksheets.Add(undefined, target);
            hidden.Name = "隐藏表";
            hidden.Visible = 0;
            const result = SheetNavigation.buildCatalog(book);
            const catalog = result.catalog;
            verify("目录在最前面，包含隐藏表且保留同名原表", result.entries === 3 && result.hidden === 1 &&
                catalog.Index === 1 && existing.Range("A1").Value2 === "原有目录" && hidden.Visible === 0);
            verify("目录单元格使用原表名", catalog.Range("A3").Value2 === target.Name);
            catalog.Range("A3").Hyperlinks.Item(1).Follow();
            verify("目录链接能跳转到含单引号的表名", app.ActiveSheet.Name === target.Name);
            SheetNavigation.followHidden(catalog, catalog.Range("A4").Hyperlinks.Item(1));
            verify("隐藏表点击路径可以显示并定位工作表", Toolbox.isVisible(hidden) && app.ActiveSheet.Name === hidden.Name);
            const newSheet = book.Worksheets.Add(catalog);
            newSheet.Name = "新表";
            const second = SheetNavigation.buildCatalog(book);
            verify("重复运行更新原目录并移回第一位", second.catalog.Name === catalog.Name && catalog.Index === 1 &&
                second.entries === 4 && catalog.Hyperlinks.Count === 4);
        });

        test("返回链接放在首行末尾并可重复运行", () => {
            const book = app.Workbooks.Add(-4167);
            const main = book.Worksheets.Item(1);
            main.Name = "标题和公式";
            main.Range("A1:C1").Merge();
            main.Range("A1").Value2 = "标题";
            main.Range("E1").Formula = '=IF(TRUE,"","")';
            const blank = book.Worksheets.Add(undefined, main);
            blank.Name = "空白首行";
            blank.Range("D3").Value2 = "第三行";
            const full = book.Worksheets.Add(undefined, blank);
            full.Name = "首行已到最后一列";
            full.Range("XFD1").Value2 = "正文";
            const result = SheetNavigation.addReturnLinks(book);
            const catalog = book.Worksheets.Item(1);
            verify("没有目录时创建；满行只列为失败", result.linked === 2 && result.failures.length === 1 &&
                catalog.Range("A1").Value2 === "工作表目录" && full.Range("XFD1").Value2 === "正文");
            verify("保留空字符串公式，空首行用 A1", main.Range("E1").HasFormula &&
                main.Range("F1").Value2 === "返回目录" && blank.Range("A1").Value2 === "返回目录");
            main.Activate();
            main.Range("F1").Hyperlinks.Item(1).Follow();
            verify("返回链接能跳转到目录", app.ActiveSheet.Name === catalog.Name);
            main.Range("H1").Value2 = "后来补的内容";
            SheetNavigation.addReturnLinks(book);
            SheetNavigation.addReturnLinks(book);
            verify("新增内容后移动链接，重复运行不生成副本", main.Hyperlinks.Count === 1 &&
                main.Range("I1").Value2 === "返回目录" && !main.Range("F1").Value2 &&
                main.Range("H1").Value2 === "后来补的内容" && catalog.Hyperlinks.Count === 3);
        });

        test("提取文件主名和后缀", () => {
            const count = BatchNames.listFolder(app, path("文件名验收"));
            const sheet = app.ActiveWorkbook.Worksheets.Item(1);
            const rows = new Map(sheet.Range("A2:B6").Value2);
            verify("仅列当前层，含隐藏文件；文件主名和最后一段后缀分列", count === 5 && rows.get("月报") === ".xlsx" &&
                rows.get("备份.tar") === ".gz" && !rows.get("说明") && rows.has("说明") &&
                rows.has(".配置") && rows.get("隐藏文件") === ".txt" && !rows.has("子目录") && !rows.has("内部文件"));
        });

        test("按选区批量新建工作簿", () => {
            const input = app.Workbooks.Add(-4167);
            const sheet = input.Worksheets.Item(1);
            sheet.Range("A1:A7").Value2 = [["销售"], ["销售"], ["无效/名称"], ["已存在.xlsx"], [7], [""], ["NUL"]];
            sheet.Range("A5").NumberFormat = "00000";
            sheet.Range("C1").Value2 = "运营.xlsx";
            app.Union(sheet.Range("A1:A7"), sheet.Range("C1")).Select();
            const entries = BatchNames.selectNames(app);
            const folder = path("批量创建验收");
            app.FileSystem.Mkdir(folder);
            app.FileSystem.WriteFile(folder + "\\已存在.xlsx", "保留原有文件");
            const result = BatchNames.createBooks(app, entries, folder);
            verify("跳过空白，读取多区域并保留前导零", entries.length === 7 &&
                result.created.join("、") === "销售.xlsx、00007.xlsx、运营.xlsx");
            verify("重复、特殊字符、现有文件及保留名逐项提示", result.failures.length === 4 &&
                result.failures.map(item => item.address).sort().join(",") === "A2,A3,A4,A7");
            const opened = app.Workbooks.Open(folder + "\\00007.xlsx", 0, true);
            verify("生成可打开的单表空白工作簿", opened.Worksheets.Count === 1 &&
                !opened.Worksheets.Item(1).Range("A1").Value2);
            opened.Close(false);
            const report = BatchNames.failureReport(app, result.failures);
            verify("未创建清单保留来源、原名称和原因",
                report.Worksheets.Item(1).Range("A3").Value2 === "A3" &&
                report.Worksheets.Item(1).Range("B3").Value2 === "无效/名称" &&
                report.Worksheets.Item(1).Range("C3").Text.length > 0);
        });

        test("按选区批量新建工作表", () => {
            const book = app.Workbooks.Add(-4167);
            const sheet = book.Worksheets.Item(1);
            sheet.Name = "原始资料";
            sheet.Range("A1:A8").Value2 = [
                ["东部"], ["西部"], ["东部"], ["包含[方括号]"], ["原始资料"],
                ["过".repeat(32)], [""], ["O'Brien"]
            ];
            sheet.Range("A1:A8").Select();
            const result = BatchNames.createSheets(app, book, BatchNames.selectNames(app));
            verify("保留原表，在末尾按选区顺序新增工作表", book.Worksheets.Count === 4 &&
                Toolbox.worksheets(book).map(item => item.Name).join(",") === "原始资料,东部,西部,O'Brien" &&
                sheet.Range("A1").Value2 === "东部");
            verify("报告重复、非法字符、现有名称和超长名称", result.failures.length === 4 &&
                result.failures.map(item => item.address).join(",") === "A3,A4,A5,A6");
        });

        test("非法表头报错且源文件可继续使用", () => {
            const before = app.Workbooks.Count;
            let error;
            try { Toolbox.mergeCurrent(app, first, [sep.Name, oct.Name], 2); } catch (e) { error = e; }
            verify("拒绝不一致表头", error && app.Workbooks.Count === before && sep.Range("B2").Value2 === 123);
        });
    } catch (error) {
        results.push(["验收准备", "失败", String(error.stack || error)]);
    } finally {
        if (second) second.Close(false);
        if (first) first.Close(false);
        const report = app.Workbooks.Add(-4167);
        const sheet = report.Worksheets.Item(1);
        const log = results.map(row => [row[0], row[1], row[2] || ""]);
        sheet.Range("A1").Resize(log.length, 3).Value2 = log;
        report.SaveAs(file("验收结果"), 51);
        report.Close(false);
    }
}
