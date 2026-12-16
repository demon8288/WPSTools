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
const next = (Number(version.split(".")[0]) + 1) + ".0.0";
const releases = "https://github.com/demon8288/WPSTools/releases";
const root = "C:\\Test User\\Roaming\\kingsoft\\wps\\jsaddons\\ChageWpsToolbox";
const helper = root + "_" + version + "\\ChageWpsUpdate.exe";
const settings = "C:\\Test User\\Roaming\\ChageWpsToolbox\\";
const pref = settings + "auto.txt", status = settings + "update.txt";

function release(v = next) {
    return { draft: false, prerelease: false, tag_name: "v" + v, html_url: releases + "/tag/v" + v };
}

function fixture(...responses) {
    const requests = [], launches = [], dialogs = [], timers = new Map();
    const fields = { current: {}, status: {}, automatic: {}, accept: {}, retry: {}, later: {} };
    const files = new Map([[helper, "helper"]]);
    const model = { closed: false, refuse: false, files, launches, dialogs, requests, fields, timers };
    const context = vm.createContext({
        URL, AbortController,
        setTimeout(fn, ms) {
            if (ms === 200) queueMicrotask(fn);
            else timers.set(fn, ms);
            return fn;
        },
        clearTimeout(fn) { timers.delete(fn); },
        Application: {
            Env: { GetAppDataPath: () => "C:/Test User/Roaming/" },
            FileSystem: {
                Exists: file => files.has(file),
                ReadFile: file => files.get(file),
                WriteFile: (file, content) => files.set(file, content)
            },
            ShowDialog(url, title, width, height, modal) {
                assert.equal(modal, false);
                dialogs.push(url);
            },
            OAAssist: { ShellExecute(file, argument) {
                launches.push([file, argument]);
                if (!model.refuse) files.set(status, next + "|downloading|" + Date.now());
            } }
        },
        window: {
            location: { href: "file:///test/updates.html" },
            addEventListener() {},
            close() { model.closed = true; }
        },
        document: { getElementById: id => fields[id] },
        async fetch(url, options) {
            requests.push(url);
            assert.equal(options.credentials, "omit");
            assert.equal(options.redirect, "error");
            const data = responses.shift();
            if (data instanceof Error) throw data;
            return { ok: !!data, json: async () => data };
        }
    });
    vm.runInContext(code, context);
    model.api = context;
    model.open = async () => {
        await vm.runInContext(dialogCode, context);
        assert.equal(fields.current.textContent, "当前版本 v" + version);
    };
    model.start = () => context.chageCheckAtStartup(new AbortController().signal);
    return model;
}

test("按数字比较版本，同版或旧版不提示，不下载", async () => {
    assert.equal(fixture().api.chageCompareVersions("1.10.0", "1.9.0"), 1);
    for (const v of [version, "0.9.0"]) {
        const f = fixture(release(v), release(v));
        await f.start();
        await f.open();
        assert.match(f.fields.status.textContent, /当前无需更新/);
        assert.equal(f.fields.later.hidden, true);
        assert.equal(f.launches.length + f.dialogs.length, 0);
    }
});

test("启动默认只提示一次，手动检查会取消尚未执行的启动任务", async () => {
    for (const manual of [false, true]) {
        const f = fixture(release());
        f.api.chageScheduleUpdateCheck();
        f.api.chageScheduleUpdateCheck();
        assert.deepEqual([...f.timers.values()], [2500]);
        if (manual) f.api.ChageCheckUpdates();
        await [...f.timers.keys()][0]();
        assert.equal(f.requests.length, manual ? 0 : 1);
        assert.deepEqual(f.dialogs, ["file:///test/updates.html" + (manual ? "" : "?available=" + next)]);
        assert.equal(f.launches.length, 0);
    }
});

test("发现新版，点击更新只启动本机助手，轮询显示等待退出状态", async () => {
    const f = fixture(release());
    await f.open();
    assert.match(f.fields.status.textContent, /发现新版/);
    assert.equal(f.fields.automatic.checked, false);
    assert.equal(f.launches.length, 0);
    await f.fields.accept.onclick();
    assert.deepEqual(f.launches, [[helper, "--download-update " + next]]);
    assert.equal(f.files.has(pref), false);
    assert.match(f.fields.status.textContent, /正在下载/);
    f.files.set(status, next + "|waiting|" + Date.now());
    [...f.timers.keys()][0]();
    assert.match(f.fields.status.textContent, /退出所有 WPS 窗口后自动安装/);
    await f.fields.accept.onclick();
    assert.equal(f.closed, true);
    assert.equal(f.launches.length, 1);
});

test("稍后提醒不会授权下载，也不保存新勾选", async () => {
    const f = fixture(release());
    await f.open();
    f.fields.automatic.checked = true;
    f.fields.later.onclick();
    assert.equal(f.closed, true);
    assert.equal(f.files.has(pref), false);
    assert.equal(f.launches.length, 0);
});

test("无新版时可开关自动更新，开启后启动直接下载", async () => {
    for (const enable of [true, false]) {
        const f = fixture(release(version), release());
        if (!enable) f.files.set(pref, "1");
        await f.open();
        assert.equal(f.fields.automatic.checked, !enable);
        f.fields.automatic.checked = enable;
        await f.fields.accept.onclick();
        assert.equal(f.files.get(pref), enable ? "1" : "0");
        await f.start();
        assert.equal(f.dialogs.length, enable ? 0 : 1);
        assert.deepEqual(f.launches, enable ? [[helper, "--download-update " + next]] : []);
    }
});

test("主查询不可用时缓存只提供版本号，不能指定下载地址或参数", async () => {
    const f = fixture(null, { label: "release", message: "v" + next, url: "https://example.com" });
    await f.open();
    assert.equal(f.requests.length, 2);
    await f.fields.accept.onclick();
    assert.deepEqual(f.launches, [[helper, "--download-update " + next]]);
    for (const bad of [next + " --install", "v" + next, "0.0.1", version, next + "\n"])
        await assert.rejects(f.api.chageStartUpdate(bad));
    assert.equal(f.launches.length, 1);
});

test("离线、预发行、草稿及异常来源均不启动助手，手动可重试", async () => {
    for (const data of [new Error("offline"), { ...release(), prerelease: true }, { ...release(), draft: true },
        release("9.0.0-beta"), { ...release(), html_url: "https://example.com" }]) {
        const bad = data instanceof Error ? [data, { label: "release", message: "error" }] : [data];
        const f = fixture(...bad, ...bad, release());
        f.files.set(pref, "1");
        await f.start();
        await f.open();
        assert.match(f.fields.status.textContent, /暂时无法获取最新版本/);
        assert.equal(f.fields.retry.hidden, false);
        assert.equal(f.launches.length + f.dialogs.length, 0);
        await f.fields.retry.onclick();
        assert.match(f.fields.status.textContent, /发现新版/);
    }
});

test("等待中不重复下载，过期状态和校验失败可重试", async () => {
    for (const [phase, age, busy] of [["waiting", 0, true], ["downloading", 0, true], ["waiting", 60000, false], ["hash", 0, false]]) {
        const f = fixture(release());
        f.files.set(status, next + "|" + phase + "|" + (Date.now() - age));
        if (busy) await f.start();
        await f.open();
        assert.equal(f.requests.length, busy ? 0 : 1);
        assert.equal(f.fields.later.hidden, busy);
        assert.equal(f.launches.length, 0);
        if (!busy) assert.match(f.fields.status.textContent, /上次更新未完成/);
    }
});

test("拒绝执行、助手缺失或设置写入失败均不能误报下载成功", async () => {
    for (const mode of ["refused", "missing", "readonly"]) {
        const f = fixture(release());
        await f.open();
        if (mode === "missing") f.files.delete(helper);
        if (mode === "refused") f.refuse = true;
        if (mode === "readonly") {
            f.api.Application.FileSystem.WriteFile = () => false;
            f.fields.automatic.checked = true;
        }
        await f.fields.accept.onclick();
        assert.match(f.fields.status.textContent, /未启动|找不到更新助手|无法保存/);
        assert.equal(f.fields.accept.disabled, false);
        assert.equal(f.closed, false);
        assert.equal(f.launches.length, mode === "refused" ? 1 : 0);
    }
});
