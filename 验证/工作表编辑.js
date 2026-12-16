"use strict";

// WPS-only checks for splitLines and removeHyperlinks. Never edit an existing book.
async function verifyChageEdits(app, directory) {
    const results = [];
    const report = directory + "\\工作表编辑验收.json";
    function check(ok, label) {
        if (!ok) throw new Error(label);
    }
    function test(label, run, file) {
        let book;
        try {
            book = file ? app.Workbooks.Open(file, 0, true) : app.Workbooks.Add(-4167);
            run(book.Worksheets.Item(1), book);
            results.push([label, "通过"]);
        } catch (error) {
            results.push([label, "失败", String(error.stack || error)]);
        } finally {
            if (book) book.Close(false);
            app.FileSystem.WriteFile(report, JSON.stringify(results, null, 2));
        }
    }
    function reject(range, reason) {
        range.Select();
        let message = "";
        try { splitLines(app); } catch (error) { message = error.message; }
        check(message.includes(reason), `${range.Address()} 应提示“${reason}”，实际为“${message}”`);
    }
    function lines(range, expected) {
        const data = Table.valuesIn(range).map(row => row[0]);
        check(range.MergeCells === false && range.HasFormula === false &&
            JSON.stringify(data) === JSON.stringify(expected), range.Address() + " " + JSON.stringify(data));
    }

    test("15 行合并格、标题、行高和对齐", sheet => {
        const area = sheet.Range("A2:A16");
        const values = [...Array(4).fill("a"), ...Array(7).fill("b"), ...Array(4).fill("c")];
        sheet.Range("A1").Value2 = "部门";
        area.Merge();
        sheet.Range("A2").Value2 = values.join("\n");
        area.HorizontalAlignment = -4108;
        area.WrapText = true;
        const height = area.Height;
        area.Select();
        splitLines(app);
        lines(area, values);
        check(sheet.Range("A1").Value2 === "部门" && area.Height === height && !area.WrapText &&
            area.HorizontalAlignment === -4131 && area.VerticalAlignment === -4107, "标题、行高或对齐方式异常");
    });

    test("普通单元格、空行、重复、前导零、等号、引号与首尾空格", sheet => {
        const values = ["00123", "=1+2", null, "'编号", " 同值 ", " 同值 ", "0", "#N/A", null];
        sheet.Range("A2").Value2 = values.join("\n");
        sheet.Range("A11").Value2 = "下方";
        sheet.Range("A2").Select();
        const previous = [app.EnableEvents, app.DisplayAlerts, app.ScreenUpdating];
        try {
            app.EnableEvents = app.DisplayAlerts = app.ScreenUpdating = false;
            splitLines(app);
            check(!app.EnableEvents && !app.DisplayAlerts && !app.ScreenUpdating, "开关未恢复");
        } finally {
            [app.EnableEvents, app.DisplayAlerts, app.ScreenUpdating] = previous;
        }
        lines(sheet.Range("A2:A10"), values);
        check(sheet.Range("A11").Value2 === "下方", "下方内容变化");
    });

    test("混合换行、多余合并行、跨列合并和相邻内容", sheet => {
        sheet.Range("C2:C6").Merge();
        sheet.Range("C2").Value2 = "甲\r\n乙\r丙";
        sheet.Range("C2").Select();
        splitLines(app);
        lines(sheet.Range("C2:C6"), ["甲", "乙", "丙", null, null]);
        sheet.Range("E2:F3").Merge();
        sheet.Range("E2").Value2 = "甲\n乙\n丙";
        sheet.Range("F4").Value2 = "旁列";
        sheet.Range("E2").Select();
        splitLines(app);
        lines(sheet.Range("E2:E4"), ["甲", "乙", "丙"]);
        check(!sheet.Range("E2:F3").MergeCells && sheet.Range("F4").Value2 === "旁列", "旁列变化");
    });

    test("已有内容、结果为空的公式及合并冲突都在写入前拦截", sheet => {
        const merged = sheet.Range("G2:G3");
        merged.Merge();
        sheet.Range("G2").Value2 = "甲\n乙\n丙";
        sheet.Range("G4").Value2 = "占用";
        reject(merged, "G4");
        check(sheet.Range("G4").Value2 === "占用", "下方内容被覆盖");
        sheet.Range("G4").Formula = '=""';
        reject(merged, "G4");
        check(sheet.Range("G4").HasFormula && merged.MergeCells && sheet.Range("G2").Value2 === "甲\n乙\n丙",
            "发生冲突时未保留原合并格或公式");
        sheet.Range("H2").Value2 = "首行\n下一行";
        sheet.Range("H3:H4").Merge();
        reject(sheet.Range("H2"), "H3");
    });

    test("隐藏行、备注、源公式、自动折行、多个选区、保护和行数上限", sheet => {
        const source = sheet.Range("A2");
        source.Value2 = "第一行\n第二行\n第三行";
        sheet.Range("A4").EntireRow.Hidden = true;
        reject(source, "隐藏");
        sheet.Range("A4").EntireRow.Hidden = false;
        sheet.Range("A3").AddComment("备注");
        reject(source, "备注");
        sheet.Range("B2").Formula = '="甲"&CHAR(10)&"乙"';
        reject(sheet.Range("B2"), "公式");
        sheet.Range("C2:C3").Merge();
        sheet.Range("C2").Value2 = "自动折行";
        sheet.Range("C2").WrapText = true;
        reject(sheet.Range("C2"), "没有换行符");
        check(sheet.Range("C2:C3").MergeCells, "自动折行被取消合并");
        reject(sheet.Range("A2:A4"), "只选中一个");
        reject(sheet.Range("A2,A5"), "只选中一个");
        sheet.Protect();
        reject(source, "保护");
        sheet.Unprotect();
        const last = sheet.Cells.Item(sheet.Rows.Count, 5);
        last.Value2 = "甲\n乙";
        reject(last, "剩余行数");
    });

    test("超链接和组合工作表不允许拆分", (sheet, book) => {
        const other = book.Worksheets.Add();
        sheet.Activate();
        sheet.Hyperlinks.Add(sheet.Range("A1"), "", "B2", "提示", "甲\n乙");
        reject(sheet.Range("A1"), "超链接");
        sheet.Select();
        other.Select(false);
        reject(sheet.Range("A1"), "组合");
    });

    test("智能表格和动态数组结果不允许拆分", sheet => {
        sheet.Range("A1:A3").Value2 = [["部门"], ["甲\n乙"], ["丙"]];
        sheet.ListObjects.Add(1, sheet.Range("A1:A3"), undefined, 1);
        reject(sheet.Range("A2"), "智能表格");
        sheet.Range("C1").Formula2 = '=IF(SEQUENCE(2)=1,"标题","甲"&CHAR(10)&"乙")';
        check(sheet.Range("C1").HasSpill, "本机未生成动态数组");
        reject(sheet.Range("C2"), "公式");
    });

    test("取消后整表不变、确认后保留图形与格式、仅改活动表", (sheet, book) => {
        const other = book.Worksheets.Add();
        sheet.Name = "课程清单";
        other.Name = "目录";
        other.Hyperlinks.Add(other.Range("A1"), "", "'课程清单'!A1", "跳转", "打开课程");
        other.Range("B1").Formula = '=HYPERLINK("#A1","保留")';
        const web = sheet.Range("A1");
        sheet.Hyperlinks.Add(web, "https://example.invalid", "", "", "课程网址");
        web.Font.Bold = true;
        web.Font.Color = 123456;
        web.Interior.Color = 0x62CCAA;
        sheet.Range("A2:B2").Merge();
        sheet.Hyperlinks.Add(sheet.Range("A2"), "", "'目录'!A1", "跳转", "返回目录");
        const shape = sheet.Shapes.AddShape(1, 5, 5, 72, 30);
        shape.TextFrame.Characters().Text = "打开资料";
        sheet.Hyperlinks.Add(shape, "https://example.invalid");
        sheet.Range("B1").Value2 = 7;
        sheet.Range("C1").Formula = '=HYPERLINK("#A1",TEXT(B1,"000"))';
        sheet.Range("C2").Formula = '=IF(TRUE,HYPERLINK("#B1","嵌套"),"x")';
        sheet.Range("C3").Formula = '="HYPERLINK(""x"")"';
        sheet.Range("D1").Formula = "=B1*2";
        sheet.Select();
        other.Select(false);
        const events = app.EnableEvents, fill = app.AutoCorrect.AutoFillFormulasInLists;
        let count;
        const cancelled = removeHyperlinks(app, n => { count = n; return false; });
        check(cancelled === null && count === 2 && sheet.Hyperlinks.Count === 3 &&
            sheet.Range("C1").HasFormula, "取消后有改动或提示有误 " + count);
        const message = removeHyperlinks(app, () => true);
        check(message.includes("已去除") && sheet.Hyperlinks.Count === 0, "未清除 " + message);
        check(web.Value2 === "课程网址" && web.Font.Bold && web.Font.Color === 123456 &&
            web.Interior.Color === 0x62CCAA, "单元格文字或格式变化");
        check(sheet.Range("A2:B2").MergeCells && sheet.Range("A2").Value2 === "返回目录", "合并格变化");
        check(sheet.Shapes.Count === 1 && shape.TextFrame.Characters().Text === "打开资料", "图形变化");
        check(sheet.Range("C1").Value2 === "007" && sheet.Range("C2").Value2 === "嵌套" &&
            sheet.Range("C1:C2").HasFormula === false && sheet.Range("C3").HasFormula, "公式转值有误");
        sheet.Range("B1").Value2 = 9;
        check(sheet.Range("C1").Value2 === "007" && sheet.Range("D1").HasFormula &&
            sheet.Range("D1").Value2 === 18, "普通公式或链接结果变化");
        check(other.Hyperlinks.Count === 1 && other.Range("B1").HasFormula && app.ActiveWindow.SelectedSheets.Count === 2,
            "同组其他表或选中状态变化");
        check(events === app.EnableEvents && fill === app.AutoCorrect.AutoFillFormulasInLists, "全局开关变化");
        check(removeHyperlinks(app, () => false)?.includes("没有"), "重复执行未提示");
    });

    test("数组、错误值、网址、等号和嵌套链接保留计算结果", sheet => {
        const array = sheet.Range("D2:D3");
        array.FormulaArray = '=HYPERLINK("#A1",ROW(D2:D3))';
        sheet.Range("E1").Formula = '=HYPERLINK("#A1",HYPERLINK("#B1","a,b"""))';
        sheet.Range("E2").Formula = '=HYPERLINK("#A1","=1+1")';
        sheet.Range("E3").Formula = '=HYPERLINK(NA(),"标签")';
        sheet.Range("E4").Formula = '=HYPERLINK("#A1","https://example.invalid/test")';
        sheet.Range("E5").Formula = '=HYPERLINK("#A1","#N/A")';
        const expected = Table.valuesIn(sheet.Range("D1:E5"));
        let count;
        removeHyperlinks(app, n => { count = n; return true; });
        check(count === 6 && !array.HasArray && sheet.Range("D1:E5").HasFormula === false, "未完整转值 " + count);
        check(JSON.stringify(expected) === JSON.stringify(Table.valuesIn(sheet.Range("D1:E5"))), "计算结果变化");
        check(sheet.Range("E3").Text === "#N/A" && sheet.Range("E3").Value2 == null &&
            sheet.Range("E5").Value2 === "#N/A" && !sheet.Hyperlinks.Count, "错误值与文本混淆");
    });

    test("无链接、保护提示和无公式时直接处理", sheet => {
        const unexpected = () => { throw new Error("不应弹出公式提示"); };
        check(removeHyperlinks(app, unexpected).includes("没有"), "空表未提示");
        sheet.Hyperlinks.Add(sheet.Range("A1"), "", "B2", "提示", "返回目录");
        sheet.Protect();
        check(removeHyperlinks(app, unexpected).includes("受保护") && sheet.Hyperlinks.Count === 1, "保护失效");
        sheet.Unprotect();
        removeHyperlinks(app, unexpected);
        check(sheet.Hyperlinks.Count === 0 && sheet.Range("A1").Value2 === "返回目录", "普通链接未清理");
    });

    const example = directory + "\\工作表编辑示例.xlsx";
    test("动态数组保留前导零和错误值", (sheet, book) => {
        sheet.Range("A1").Formula2 = '=IF(SEQUENCE(2)=1,HYPERLINK("#A1","007"),NA())';
        check(sheet.Range("A1").HasSpill, "动态数组未展开");
        sheet.Hyperlinks.Add(sheet.Range("A3"), "", "B2", "提示", "返回目录");
        sheet.Range("B1:B4").Merge();
        sheet.Range("B1").Value2 = "007\n\n=1+2\n乙";
        sheet.Range("B1").Select();
        splitLines(app);
        removeHyperlinks(app, count => count === 1);
        check(!sheet.Range("A1").HasSpill && sheet.Range("A1").Value2 === "007" &&
            sheet.Range("A2").Text === "#N/A", "动态数组结果异常");
        book.SaveAs(example, 51);
    });
    test("保存后重开仍保留拆分结果、链接文字和错误值", result => {
        check(!result.Hyperlinks.Count && result.Range("A3").Value2 === "返回目录", "链接未去除");
        check(result.Range("A1").Value2 === "007" && result.Range("A2").Text === "#N/A" &&
            result.Range("A1:A2").HasFormula === false, "动态数组结果异常");
        lines(result.Range("B1:B4"), ["007", null, "=1+2", "乙"]);
    }, example);

    // End-to-end: unprotect writes a new file and leaves the source untouched.
    let source;
    try {
        source = app.Workbooks.Add(-4167);
        const first = source.Worksheets.Item(1);
        first.Name = "加锁表";
        first.Range("A1:B2").Value2 = [["项目", "数值"], ["甲", 123]];
        first.Range("B2").NumberFormat = "00000";
        const second = source.Worksheets.Add(undefined, first);
        second.Name = "普通表";
        second.Range("A1").Value2 = "只读数据";
        first.Protect("1234");
        const sourceFile = path("解除保护源.xlsx");
        Toolbox.withoutAlerts(app, () => source.SaveAs(sourceFile, 51));
        const folder = path("解除保护输出");
        if (!app.FileSystem.Exists(folder)) app.FileSystem.Mkdir(folder);
        const result = await SheetUnprotect.unprotect(app, source, folder);
        check(result.sheets === 1 && result.removed === 1, "受保护表数量或解除数量不符");
        check(first.ProtectContents && source.Worksheets.Item(2).Name === "普通表", "原工作簿被改动");
        check(app.FileSystem.Exists(result.target) && /_已解除保护\.xlsx$/i.test(result.target), "输出文件未生成或命名错误");
        const opened = app.Workbooks.Open(result.target, 0, true);
        try {
            check(opened.Worksheets.Count === 2, "输出工作表数量不符");
            check(!opened.Worksheets.Item("加锁表").ProtectContents, "输出表的保护未解除");
            check(opened.Worksheets.Item("加锁表").Range("B2").Text === "00123" &&
                opened.Worksheets.Item("普通表").Range("A1").Value2 === "只读数据", "内容或格式丢失");
        } finally {
            opened.Close(false);
        }
        results.push(["解除工作表保护：生成新文件且保留内容", "通过"]);
    } catch (error) {
        results.push(["解除工作表保护：生成新文件且保留内容", "失败", String(error.stack || error)]);
    } finally {
        if (source) source.Close(false);
        app.FileSystem.WriteFile(report, JSON.stringify(results, null, 2));
    }
}
