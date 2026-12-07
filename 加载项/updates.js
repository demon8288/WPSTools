"use strict";

const chageWpsVersion = "1.4.0";
const chageReleaseBase = "https://github.com/demon8288/WPSTools/releases";

function ChageCheckUpdates() {
    try {
        const url = new URL("updates.html", window.location.href);
        Application.ShowDialog(url.href, "查哥工具箱 · 检查更新", 420, 240, true);
    } catch (error) {
        alert("无法打开检查更新窗口。\n" + error.message);
    }
    return true;
}

function chageReleaseFromTag(tag) {
    const match = typeof tag === "string" && /^v?((?:0|[1-9]\d{0,8})\.(?:0|[1-9]\d{0,8})\.(?:0|[1-9]\d{0,8}))$/.exec(tag);
    if (!match) throw new Error("无法识别正式版版本号。");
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
        const response = await fetch(url, { signal: request.signal, credentials: "omit", referrerPolicy: "no-referrer" });
        if (!response.ok) throw new Error("版本查询失败。");
        return await response.json();
    } finally {
        clearTimeout(timeout);
        signal.removeEventListener("abort", abort);
    }
}

async function chageLatestRelease(signal) {
    try {
        const data = await chageReadReleaseJson("https://api.github.com/repos/demon8288/WPSTools/releases/latest", signal);
        const release = chageReleaseFromTag(data.tag_name);
        if (data.draft !== false || data.prerelease !== false || data.html_url !== release.page)
            throw new Error("无法确认正式版。");
        return release;
    } catch (error) {
        if (signal.aborted) throw error;
    }
    // The public release badge caches GitHub's latest published (non-prerelease) tag.
    const badge = await chageReadReleaseJson("https://img.shields.io/github/v/release/demon8288/WPSTools.json", signal);
    if (badge.label !== "release" || badge.isError) throw new Error("无法读取正式版标签。");
    return { version: chageReleaseFromTag(badge.message).version, page: chageReleaseBase + "/latest" };
}
