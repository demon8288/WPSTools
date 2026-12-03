"use strict";

(() => {
    const app = window.Application;
    const mode = new URLSearchParams(location.search).get("mode");
    const options = {
        merge: ["当前簿选表合并", "合并到新工作簿"],
        collect: ["多簿合为多表", "开始合并"],
        stack: ["多簿合为一表", "开始合并"],
        tabs: ["按列拆成工作表", "生成工作表"],
        files: ["按列拆成工作簿", "选择保存位置…"]
    };
    const element = id => document.getElementById(id);
    const list = element("items");
    const tools = element("tools");
    const field = element("field");
    const submit = element("submit");
    const status = element("status");
    const source = app.ActiveWorkbook;
    const selectedFiles = new Map();
    let data, groups;
    let running = false;

    function report(text, error = false) {
        status.hidden = !text;
        status.textContent = text;
        status.classList.toggle("error", error);
    }

    function button(label, action) {
        const control = document.createElement("button");
        control.type = "button";
        control.textContent = label;
        control.addEventListener("click", () => {
            try { action(); } catch (error) { report(error.message, true); }
        });
        tools.append(control);
        return control;
    }

    function choice(value, label, checked) {
        const item = document.createElement("label");
        const checkbox = document.createElement("input");
        checkbox.type = "checkbox";
        checkbox.value = value;
        checkbox.checked = checked;
        item.append(checkbox, document.createTextNode(label));
        list.append(item);
    }

    const choices = () => Array.from(list.querySelectorAll("input"));
    const checked = () => choices().filter(item => item.checked).map(item => item.value);

    function browse(folder) {
        const dialog = app.FileDialog(folder ? 4 : 3);
        dialog.Title = folder ? "选择保存位置" : "选择工作簿";
        dialog.AllowMultiSelect = !folder;
        if (!folder) {
            dialog.Filters.Clear();
            dialog.Filters.Add("工作簿", "*.xlsx;*.xlsm;*.xlsb;*.xls;*.et");
        }
        if (dialog.Show() !== -1) return [];
        return Array.from({ length: dialog.SelectedItems.Count }, (_, i) => dialog.SelectedItems.Item(i + 1));
    }

    function configureMerge() {
        element("summary").textContent = `从「${source.Name}」勾选工作表。列顺序可以不同，表头名称需要一致。`;
        element("header-control").hidden = false;
        list.hidden = tools.hidden = false;
        const refresh = () => { submit.disabled = !checked().length; };
        for (const sheet of Toolbox.worksheets(source)) {
            const visible = Toolbox.isVisible(sheet);
            choice(sheet.Name, sheet.Name + (visible ? "" : "（隐藏）"), visible);
        }
        for (const [label, value] of [["全选", true], ["全不选", false]]) {
            button(label, () => { choices().forEach(item => { item.checked = value; }); refresh(); });
        }
        list.addEventListener("change", refresh);
        refresh();
    }

    function configureBooks() {
        element("summary").textContent = mode === "collect"
            ? "保留各工作表的版式和公式，合为一个新工作簿。"
            : "按表头对齐明细，缺少的字段留空，并标明每条记录的来源。";
        element("header-control").hidden = mode === "collect";
        list.hidden = tools.hidden = false;
        function refresh() {
            list.replaceChildren();
            for (const [id, path] of selectedFiles) choice(id, path, false);
            submit.disabled = !selectedFiles.size;
            report(selectedFiles.size ? `已选 ${selectedFiles.size} 个工作簿。勾选列表项可移除。` : "");
        }
        button("添加工作簿…", () => {
            for (const path of browse(false)) {
                if (!/\.(xlsx|xlsm|xlsb|xls|et)$/i.test(path)) throw new Error("请选择支持的工作簿文件。");
                selectedFiles.set(path.toLowerCase(), path);
            }
            refresh();
        });
        button("移除勾选项", () => {
            checked().forEach(id => selectedFiles.delete(id));
            refresh();
        });
    }

    function configureSplit() {
        data = Table.read(Table.selectedRange(app));
        element("summary").textContent = `「${data.sheet}」${data.address} · 共 ${data.records.length} 条有效记录，包含筛选隐藏的行。`;
        element("field-control").hidden = element("preview").hidden = false;
        element("output-label").textContent = mode === "files" ? "输出文件" : "输出工作表";
        data.fields.forEach((name, index) => field.add(new Option(name, index)));
        field.selectedIndex = Math.max(0, data.fields.indexOf("部门"));
        function refresh() {
            groups = Table.groups(data, field.selectedIndex, mode === "files");
            const rows = document.createDocumentFragment();
            for (const group of groups.slice(0, 100)) {
                const tr = document.createElement("tr");
                for (const value of [group.label, group.name + (mode === "files" ? ".xlsx" : ""), group.rows.length]) {
                    tr.insertCell().textContent = value;
                }
                rows.append(tr);
            }
            element("groups").replaceChildren(rows);
            const unit = mode === "files" ? "个独立文件" : "张工作表";
            report(`将生成 ${groups.length} ${unit}。` + (groups.length > 100 ? "预览前 100 个分组。" : ""));
            submit.disabled = false;
        }
        field.addEventListener("change", refresh);
        refresh();
    }

    function finish(message, error = false) {
        report(message, error);
        document.querySelectorAll("form input, form select, #tools button").forEach(item => { item.disabled = true; });
        submit.hidden = true;
        element("cancel").textContent = "关闭";
    }

    try {
        if (!Object.prototype.hasOwnProperty.call(options, mode)) throw new Error("无法识别此命令。");
        element("title").textContent = options[mode][0];
        submit.textContent = options[mode][1];
        if (mode === "merge") configureMerge();
        else if (mode === "collect" || mode === "stack") configureBooks();
        else configureSplit();
    } catch (error) {
        finish(error.message, true);
    }

    element("cancel").addEventListener("click", () => window.close());
    element("form").addEventListener("submit", event => {
        event.preventDefault();
        if (running || submit.disabled || submit.hidden) return;
        running = true;
        submit.disabled = true;
        try {
            const header = element("header").value;
            if (mode === "merge") {
                const result = Toolbox.mergeCurrent(app, source, checked(), header);
                finish(`已汇总 ${result.sheets} 张表、${result.rows} 条记录。请在新工作簿查看“行数核对”表。`);
            } else if (mode === "stack" || mode === "collect") {
                const result = Toolbox.mergeBooks(app, Array.from(selectedFiles.values()), mode === "collect", header);
                finish(mode === "collect"
                    ? `已从 ${result.files} 个工作簿收集 ${result.sheets} 张工作表。`
                    : `已从 ${result.files} 个工作簿汇总 ${result.rows} 条明细。` +
                        (result.empty ? `其中 ${result.empty} 张工作表在表头行及以下为空。` : ""));
            } else if (mode === "tabs") {
                Toolbox.splitSheets(app, data, groups);
                finish(`已生成 ${groups.length} 张工作表，共 ${data.records.length} 条记录。`);
            } else {
                const [parent] = browse(true);
                if (!parent) return;
                const result = Toolbox.splitFiles(app, data, groups, parent);
                finish(`成功 ${result.successes} 份，失败 ${result.failures} 份。详见“处理清单.txt”。\n${result.directory}`, result.failures > 0);
            }
        } catch (error) {
            report(error.message, true);
        } finally {
            running = false;
            submit.disabled = false;
        }
    });
})();
