"use strict";

const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const test = require("node:test");

const addon = path.join(__dirname, "..", "加载项");
const code = fs.readFileSync(path.join(addon, "updates.js"), "utf8");
const html = fs.readFileSync(path.join(addon, "updates.html"), "utf8");
const dialogCode = html.match(/<script>([\s\S]*?)<\/script>/)[1];
const version = JSON.parse(fs.readFileSync(path.join(addon, "package.json"), "utf8")).version;
const nextTag = "v" + (Number(version.split(".")[0]) + 1) + ".0.0";
const releases = "https://github.com/demon8288/WPSTools/releases";

function release(tag) {
    return { draft: false, prerelease: false, tag_name: tag, html_url: releases + "/tag/" + tag };
}

async function openDialog(...responses) {
    const requests = [], opened = [];
    const fields = { current: {}, status: {}, open: { hidden: true }, close: {} };
    const context = vm.createContext({
        URL, AbortController, setTimeout, clearTimeout,
        Application: { OAAssist: { ShellExecute: url => opened.push(url) } },
        window: { addEventListener() {} },
        document: { getElementById: id => fields[id] },
        async fetch(url, options) {
            requests.push(url);
            assert.equal(options.credentials, "omit");
            const response = responses.shift();
            if (response instanceof Error) throw response;
            return { ok: !!response, json: async () => response };
        }
    });
    vm.runInContext(code, context);
    await vm.runInContext(dialogCode, context);
    assert.equal(fields.current.textContent, "当前版本 v" + version);
    assert.equal(opened.length, 0);
    return { requests, opened, fields };
}

test("相同和较低的正式版无需更新", async () => {
    for (const tag of ["v" + version, "v0.9.0"]) {
        const { fields, requests } = await openDialog(release(tag));
        assert.match(fields.status.textContent, /当前无需更新/);
        assert.equal(fields.open.hidden, true);
        assert.deepEqual(requests, ["https://api.github.com/repos/demon8288/WPSTools/releases/latest"]);
    }
});

test("按数字比较版本，用户点击后打开对应的 WPS 发布页", async () => {
    const compare = vm.runInNewContext(code + "\nchageCompareVersions");
    assert.equal(compare("1.10.0", "1.9.0"), 1);
    assert.equal(compare("1.4.1", "1.4.0"), 1);
    const { fields, opened } = await openDialog(release(nextTag));
    assert.ok(fields.status.textContent.includes("发现新版 " + nextTag));
    assert.equal(fields.open.hidden, false);
    fields.open.onclick();
    assert.deepEqual(opened, [releases + "/tag/" + nextTag]);
});

test("主查询失败时读取缓存标签，下载仍走 GitHub", async () => {
    const { fields, opened, requests } = await openDialog(null, { label: "release", message: nextTag });
    assert.ok(fields.status.textContent.includes("发现新版 " + nextTag));
    assert.equal(requests.length, 2);
    fields.open.onclick();
    assert.deepEqual(opened, [releases + "/latest"]);
});

test("离线、预发行、草稿及异常来源都不能触发新版下载提示", async () => {
    const next = release("v9.0.0");
    for (const data of [new Error("offline"), { ...next, prerelease: true }, { ...next, draft: true },
        release("v9.0.0-beta"), { ...next, html_url: "https://example.com" }]) {
        const { fields, opened } = await openDialog(data, { label: "release", message: "unavailable" });
        assert.match(fields.status.textContent, /暂时无法获取最新版本/);
        assert.equal(fields.open.textContent, "查看发布页");
        fields.open.onclick();
        assert.deepEqual(opened, [releases + "/latest"]);
    }
});
