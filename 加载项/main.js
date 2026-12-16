"use strict";

const chageTitles = Object.freeze({
    merge: "当前簿选表合并",
    collect: "多簿合为多表",
    stack: "多簿合为一表",
    tabs: "按列拆成工作表",
    files: "按列拆成工作簿"
});

function ChageIcon(control) {
    return "图标/" + control.Id + "-32.png";
}

function ChageLoad() {
    Application.ApiEvent.AddApiEventListener("SheetFollowHyperlink", ChageFollowHyperlink);
    chageScheduleUpdateCheck();
    return true;
}

function ChageFollowHyperlink(sheet, hyperlink) {
    try {
        SheetNavigation.followHidden(sheet, hyperlink);
    } catch (error) {
        alert(error.message);
    }
}

function chageChooseFolder(app, title) {
    const picker = app.FileDialog(4);
    picker.Title = title;
    return picker.Show() === -1 ? picker.SelectedItems.Item(1) : null;
}

function ChageSheets(control) {
    try {
        const app = Application;
        const book = app.ActiveWorkbook;
        if (!book) throw new Error("请先打开要处理的工作簿。");
        switch (control.Id) {
            case "splitLines":
                splitLines(app);
                break;
            case "removeHyperlinks": {
                const message = removeHyperlinks(app, count => confirm(
                    `当前工作表中有 ${count} 处 HYPERLINK 公式。去除链接会将这些公式转为当前计算结果。是否继续？`
                ));
                if (message) alert(message);
                break;
            }
            case "exportSheets": {
                const folder = chageChooseFolder(app, "选择导出位置");
                if (!folder) return true;
                const result = Toolbox.exportSheets(app, book, folder);
                alert(`已导出 ${result.successes} 份，失败 ${result.failures} 份。详见“处理清单.txt”。\n${result.directory}`);
                break;
            }
            case "catalog":
                SheetNavigation.buildCatalog(book);
                break;
            case "backLinks": {
                const result = SheetNavigation.addReturnLinks(book);
                const note = result.failures.length
                    ? `\n未写入 ${result.failures.length} 张。\n${result.failures.slice(0, 5).join("\n")}` : "";
                alert(`已为 ${result.linked} 张工作表设置返回目录链接。${note}`);
                break;
            }
        }
    } catch (error) {
        alert(error.message);
    }
    return true;
}

function ChageBatches(control) {
    const app = Application;
    try {
        if (control.Id === "fileList") {
            const folder = chageChooseFolder(app, "选择要提取文件名的文件夹");
            if (!folder) return true;
            const count = BatchNames.listFolder(app, folder);
            if (!count) alert("该文件夹这一层没有文件。");
            return true;
        }
        const entries = BatchNames.selectNames(app);
        const books = control.Id === "createBooks";
        let result;
        if (books) {
            const folder = chageChooseFolder(app, "选择新工作簿的保存位置");
            if (!folder) return true;
            result = BatchNames.createBooks(app, entries, folder);
        } else {
            result = BatchNames.createSheets(app, app.ActiveWorkbook, entries);
        }
        const unit = books ? "个工作簿" : "张工作表";
        let summary = `成功创建 ${result.created.length} ${unit}。`;
        if (result.failures.length) {
            BatchNames.failureReport(app, result.failures);
            summary += `\n${result.failures.length} 项未创建，原名称和原因已列在“未创建清单”。`;
        }
        alert(summary);
    } catch (error) {
        alert(error.message);
    }
    return true;
}

function ChageClick(control) {
    const mode = control.Id;
    if (!Object.prototype.hasOwnProperty.call(chageTitles, mode)) return false;
    if (mode !== "collect" && mode !== "stack" && !Application.ActiveWorkbook) {
        alert("请先打开要处理的工作簿。");
        return true;
    }
    const url = new URL("dialog.html", window.location.href);
    url.searchParams.set("mode", mode);
    const scale = window.devicePixelRatio || 1;
    Application.ShowDialog(url.href, chageTitles[mode], 570 * scale, 500 * scale, true);
    return true;
}
