"use strict";

const SheetUnprotect = (() => {
    // sheetProtection is a leaf element in SpreadsheetML. Match both the self-closing
    // form and the rarely seen explicit close form, with or without a namespace prefix.
    const SHEET_PROTECTION = /<(?:[\w.-]+:)?sheetProtection\b[^>]*\/?>(?:<\/(?:[\w.-]+:)?sheetProtection>)?/gi;
    const XML_PART = /^xl\/(?:worksheets|chartsheets)\/[^/\\]+\.xml$/i;
    const SUPPORTED = /\.(xlsx|xlsm)$/i;

    function token() {
        return Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 10);
    }

    function protectedSheets(book) {
        const names = [];
        for (let index = 1; index <= book.Sheets.Count; index++) {
            const sheet = book.Sheets.Item(index);
            if (sheet.Type === -4167 && sheet.ProtectContents) names.push(sheet.Name);
        }
        return names;
    }

    function binaryToBytes(binary) {
        const bytes = new Uint8Array(binary.length);
        for (let index = 0; index < binary.length; index++) {
            bytes[index] = binary.charCodeAt(index) & 0xFF;
        }
        return bytes;
    }

    function bytesToBinary(bytes) {
        const chunks = [];
        const size = 0x8000;
        for (let index = 0; index < bytes.length; index += size) {
            chunks.push(String.fromCharCode.apply(null, bytes.subarray(index, index + size)));
        }
        return chunks.join("");
    }

    async function rewrite(binary) {
        if (typeof JSZip !== "function") throw new Error("缺少压缩包处理组件，请检查安装是否完整。");
        const zip = await JSZip.loadAsync(binaryToBytes(binary));
        const parts = Object.keys(zip.files).filter(name => XML_PART.test(name));
        let removed = 0;
        for (const name of parts) {
            const entry = zip.file(name);
            const xml = await entry.async("string");
            const stripped = xml.replace(SHEET_PROTECTION, "");
            if (stripped !== xml) {
                zip.file(name, stripped);
                removed++;
            }
        }
        const bytes = await zip.generateAsync({
            type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 }
        });
        return { binary: bytesToBinary(bytes), removed };
    }

    async function unprotect(app, book, folder) {
        const fullName = String(book.FullName || "");
        if (fullName && !SUPPORTED.test(fullName)) {
            throw new Error("本功能仅支持 xlsx 和 xlsm 格式。请先将当前工作簿另存为这两种格式之一。");
        }
        const sheets = protectedSheets(book);
        if (!sheets.length) throw new Error("当前工作簿没有受保护的工作表。");

        const fs = app.FileSystem;
        const extension = book.HasVBProject ? ".xlsm" : ".xlsx";
        const base = String(book.Name || "").replace(SUPPORTED, "") || "工作簿";
        const target = Toolbox.join(folder, base + "_已解除保护" + extension);
        if (fs.Exists(target)) throw new Error("目标位置已有同名文件，请先移走或改名：\n" + target);

        const temp = Toolbox.join(app.Env.GetTempPath(), "Chage-Unprotect-" + token() + extension);
        try {
            Toolbox.withoutAlerts(app, () => book.SaveCopyAs(temp));
            if (!fs.Exists(temp)) throw new Error("WPS 未能生成工作簿副本。");
            const binary = fs.readAsBinaryString(temp);
            if (typeof binary !== "string" || !binary.length) throw new Error("无法读取工作簿副本。");
            const result = await rewrite(binary);
            if (!result.removed) throw new Error("未在副本中找到工作表保护标记，原文件可能并未设置工作表保护。");
            if (!fs.writeAsBinaryString(target, result.binary)) throw new Error("无法写入解除保护后的文件。");
            if (!fs.Exists(target)) throw new Error("WPS 未生成输出文件。");
            return { target, removed: result.removed, sheets: sheets.length };
        } finally {
            if (fs.Exists(temp)) fs.Remove(temp);
        }
    }

    return { protectedSheets, unprotect };
})();
