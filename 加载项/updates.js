"use strict";

const chageWpsVersion = "1.7.0";
const chageReleaseBase = "https://github.com/demon8288/WPSTools/releases";
let chageStartupCheck = null;

function chageShowUpdates(available) {
    const url = new URL("updates.html", window.location.href);
    if (available) url.searchParams.set("available", available);
    Application.ShowDialog(url.href, "查哥工具箱 · 检查更新", 472, 320, false);
}

function ChageCheckUpdates() {
    if (chageStartupCheck) chageStartupCheck.abort();
    try { chageShowUpdates(); }
    catch (error) { alert("无法打开检查更新窗口。\n" + error.message); }
    return true;
}

function chageReleaseFromTag(tag) {
    const match = typeof tag === "string" && /^v?((?:0|[1-9]\d{0,4})\.(?:0|[1-9]\d{0,4})\.(?:0|[1-9]\d{0,4}))$/.exec(tag);
    if (!match || match[0] !== tag) throw new Error("无法识别正式版版本号。");
    return { version: match[1], page: chageReleaseBase + "/tag/" + tag };
}

function chageCompareVersions(left, right) {
    const a = left.split(".").map(Number);
    const b = right.split(".").map(Number);
    for (let i = 0; i < 3; i++) {
        if (a[i] !== b[i]) return a[i] > b[i] ? 1 : -1;
    }
    return 0;
}

async function chageReadReleaseJson(url, signal) {
    if (signal.aborted) throw new Error("检查已结束。");
    const request = new AbortController();
    const abort = () => request.abort();
    const timeout = setTimeout(abort, 6000);
    signal.addEventListener("abort", abort);
    try {
        const response = await fetch(url, { signal: request.signal, credentials: "omit",
            redirect: "error", cache: "no-store", referrerPolicy: "no-referrer" });
        if (!response.ok) throw new Error("版本查询失败。");
        return await response.json();
    } finally {
        clearTimeout(timeout);
        signal.removeEventListener("abort", abort);
    }
}

async function chageLatestRelease(signal) {
    let data;
    try {
        data = await chageReadReleaseJson("https://api.github.com/repos/demon8288/WPSTools/releases/latest", signal);
    } catch (error) {
        if (signal.aborted) throw error;
        // 缓存标签只作提示。助手必须另外取得 GitHub 最新正式版及其摘要。
        const badge = await chageReadReleaseJson("https://img.shields.io/github/v/release/demon8288/WPSTools.json", signal);
        if (badge.label !== "release" || badge.isError) throw new Error("无法读取正式版标签。");
        return chageReleaseFromTag(badge.message);
    }
    const release = chageReleaseFromTag(data.tag_name);
    if (data.draft !== false || data.prerelease !== false || data.html_url !== release.page ||
        data.tag_name !== "v" + release.version) throw new Error("无法确认正式版。");
    return release;
}

function chageAppData() {
    const base = Application.Env.GetAppDataPath().replace(/\//g, "\\").replace(/\\+$/, "");
    if (!base) throw new Error("未找到用户配置目录。");
    return base;
}

function chageUpdateRoot() {
    return chageAppData() + "\\ChageWpsToolbox\\";
}

function chageUpdateValue(file) {
    const fs = Application.FileSystem;
    const path = chageUpdateRoot() + file;
    if (!fs.Exists(path)) return "";
    const value = fs.ReadFile(path);
    return (typeof value === "string" ? value : String(fs.readFileString(path))).trim();
}

function chageAutomaticUpdates() {
    try { return chageUpdateValue("auto.txt") === "1"; }
    catch (_) { return false; }
}

function chageSaveAutomatic(enabled) {
    const value = enabled ? "1" : "0";
    try {
        if (chageUpdateValue("auto.txt") === value) return;
        Application.FileSystem.WriteFile(chageUpdateRoot() + "auto.txt", value);
        if (chageUpdateValue("auto.txt") === value) return;
    } catch (_) { /* 由界面提示设置未保存 */ }
    throw new Error("无法保存自动更新设置，请检查用户配置目录的写入权限。");
}

function chageUpdateStatus() {
    try {
        const [target, phase, time] = chageUpdateValue("update.txt").split("|");
        const version = chageReleaseFromTag(target).version;
        const stamp = Number(time), age = Date.now() - stamp;
        if (chageCompareVersions(version, chageWpsVersion) <= 0 || !Number.isFinite(age) || age < -5000) return null;
        const active = { downloading: "正在下载并校验安装包，可继续工作。", waiting: "已下载并校验。保存文档并退出所有 WPS 窗口后自动安装。", installing: "正在安装，请稍后再打开 WPS。" };
        const failure = { network: "下载失败，请检查网络后重试。", release: "正式版已变化，请重新检查。", asset: "无法确认正式版附件或校验信息。",
            hash: "安装包校验未通过，已停止更新。", identity: "安装包内部版本不符，已停止更新。",
            changed: "本机安装状态已改变，请重新打开 WPS。", install: "安装未完成，请确认所有 WPS 窗口已关闭后重试。" };
        if (phase === "done") return null;
        const busy = Object.prototype.hasOwnProperty.call(active, phase) && age < (phase === "waiting" ? 35000 : 180000);
        const error = Object.prototype.hasOwnProperty.call(failure, phase) ? failure[phase] : "更新未完成，请重新检查。";
        return { version, phase, stamp, busy, text: busy ? active[phase] : error };
    } catch (_) { return null; }
}

async function chageStartUpdate(version) {
    if (chageReleaseFromTag(version).version !== version || chageCompareVersions(version, chageWpsVersion) <= 0)
        throw new Error("不能安装相同或更早的版本。");
    const previous = chageUpdateStatus();
    if (previous && previous.busy) return previous;
    const path = chageAppData() + "\\kingsoft\\wps\\jsaddons\\ChageWpsToolbox_" + chageWpsVersion + "\\ChageWpsUpdate.exe";
    if (!Application.FileSystem.Exists(path)) throw new Error("找不到更新助手，请重新安装本版工具箱。");
    const started = Date.now();
    Application.OAAssist.ShellExecute(path, "--download-update " + version);
    // WPS 拒绝执行时也可能正常返回，必须收到助手的状态才能提示任务已经开始。
    for (let attempt = 0; attempt < 30; attempt++) {
        const state = chageUpdateStatus();
        if (state && state.version === version && state.stamp >= started &&
            (!previous || previous.stamp !== state.stamp || previous.phase !== state.phase)) return state;
        await new Promise(resolve => setTimeout(resolve, 200));
    }
    throw new Error("更新助手未启动。若 WPS 弹出安全提示，请核对 ChageWpsUpdate.exe 的来源后再决定是否允许。");
}

async function chageCheckAtStartup(signal) {
    try {
        if (signal.aborted || chageUpdateStatus()?.busy) return;
        const release = await chageLatestRelease(signal);
        if (signal.aborted || chageCompareVersions(release.version, chageWpsVersion) <= 0 ||
            chageUpdateStatus()?.busy) return;
        if (chageAutomaticUpdates()) {
            await chageStartUpdate(release.version);
        } else {
            chageShowUpdates(release.version);
        }
    } catch (_) { /* 断网、取消授权时不打断工作，用户可以手动重试。 */ }
}

function chageScheduleUpdateCheck() {
    if (chageStartupCheck) return;
    chageStartupCheck = new AbortController();
    const signal = chageStartupCheck.signal;
    window.addEventListener("pagehide", () => chageStartupCheck.abort(), { once: true });
    setTimeout(() => chageCheckAtStartup(signal), 2500);
}
