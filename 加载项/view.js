"use strict";

function chageRevealSheets(app, book) {
    const hidden = Toolbox.worksheets(book).filter(sheet => !Toolbox.isVisible(sheet))
        .map(sheet => ({ sheet, visibility: sheet.Visible }));
    if (!hidden.length) return 0;
    if (book.ProtectStructure) throw new Error("工作簿结构已受保护，请先解除结构保护，再取消隐藏。");

    const events = app.EnableEvents;
    const screen = app.ScreenUpdating;
    const changed = [];
    try {
        app.EnableEvents = false;
        app.ScreenUpdating = false;
        for (const item of hidden) {
            item.sheet.Visible = -1;
            if (!Toolbox.isVisible(item.sheet)) throw new Error("未能显示工作表「" + item.sheet.Name + "」。");
            changed.push(item);
        }
        return changed.length;
    } catch (error) {
        const failed = [];
        for (const item of changed.reverse()) {
            try { item.sheet.Visible = item.visibility; } catch (_) { failed.push(item.sheet.Name); }
        }
        if (failed.length) throw new Error(error.message + "\n以下工作表未能恢复原来的隐藏状态：" + failed.join("、"));
        throw error;
    } finally {
        try { app.ScreenUpdating = screen; } finally { app.EnableEvents = events; }
    }
}

function ChageShowSheets() {
    try {
        const app = Application;
        const book = app.ActiveWorkbook;
        if (!book) throw new Error("请先打开要处理的工作簿。");
        const count = chageRevealSheets(app, book);
        alert(count ? "已显示 " + count + " 张工作表。请按需保存当前工作簿。" : "当前工作簿的所有工作表都已显示。");
    } catch (error) {
        alert(error.message);
    }
    return true;
}

async function ChageUnprotect() {
    try {
        const app = Application;
        const book = app.ActiveWorkbook;
        if (!book) throw new Error("请先打开要处理的工作簿。");
        const folder = chageChooseFolder(app, "选择解除保护后文件的保存位置");
        if (!folder) return true;
        const result = await SheetUnprotect.unprotect(app, book, folder);
        alert(`已解除 ${result.removed} 张工作表的保护，共 ${result.sheets} 张原受保护工作表。\n原文件未修改，结果保存在：\n${result.target}`);
    } catch (error) {
        alert(error.message || String(error));
    }
    return true;
}

const chageQrCards = Object.freeze({
    officialAccount: { title: "关注公众号", file: "official.png", ratio: 1074 / 1431 },
    contactChage: { title: "联系查哥", file: "contact.jpg", ratio: 888 / 1131 },
    qqGroup: { title: "加入QQ群", file: "group.jpg", ratio: 1284 / 2283 }
});

function ChageAbout(control) {
    try {
        if (control.Id === "chageHome") {
            Application.OAAssist.ShellExecute("https://www.claioffice.com/");
            return true;
        }
        const card = chageQrCards[control.Id];
        if (!card) return false;
        const url = new URL("about.html", window.location.href);
        url.searchParams.set("card", control.Id);
        // The hidden ribbon host can report a zero-sized screen in desktop WPS.
        const screenHeight = window.screen.availHeight >= 400 ? window.screen.availHeight : 800;
        const screenWidth = window.screen.availWidth >= 320 ? window.screen.availWidth : 1024;
        const height = Math.min(680, screenHeight * 0.76, screenWidth * 0.84 / card.ratio);
        Application.ShowDialog(url.href, card.title, Math.ceil(height * card.ratio + 16),
            Math.ceil(height + 16), false);
    } catch (error) {
        alert(error.message);
    }
    return true;
}
