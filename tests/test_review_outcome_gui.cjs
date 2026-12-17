// Optional regression test: node tests/test_review_outcome_gui.cjs
// Test the actual polling, download and presentation functions with a fake DOM
// and HTTP responses. No browser, network or third-party packages required.
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const assert = require("node:assert/strict");
const source = fs.readFileSync(path.join(__dirname, "../static/javascript/script.js"), "utf8");
const functions = source.slice(source.indexOf("async function pollForResult("),
                               source.indexOf("let processingTimer = null;"));
const coverage = (planned, completed, failed, skipped) =>
    ({planned, completed, failed, skipped, pending: 0, attempts: completed + failed});
const complete = {
    outcome: "complete", local: {state: "complete", coverage: coverage(2, 2, 0, 0)},
    global: {state: "not_requested", coverage: null}, reasons: [], stopped_by: null
};
const partial = {
    outcome: "partial", local: {state: "partial", coverage: coverage(4, 1, 1, 2)},
    global: {state: "skipped", coverage: coverage(1, 0, 0, 1)},
    reasons: [{phase: "local", code: "openai_quota", message: "Kvoten är förbrukad."}],
    stopped_by: {phase: "local", code: "openai_quota"}
};
const failed = {
    outcome: "failed", local: {state: "failed", coverage: coverage(1, 0, 1, 0)},
    global: {state: "not_requested", coverage: null},
    reasons: [{phase: "local", code: "openai_key_rejected", message: "Nyckeln avvisades."}],
    stopped_by: {phase: "local", code: "openai_key_rejected"}
};
const docxType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
async function simulate(outcome, details, header = outcome, options = {}) {
    const panel = {
        open: false, dataset: {}, opened: 0,
        showModal() {if (this.open) throw new Error("Duplicate dialog"); this.open = true; this.opened++;},
        close() {this.open = false;}
    };
    const title = {};
    const intro = {};
    const lines = [];
    const list = {replaceChildren(){lines.length = 0;}, append(item){lines.push(item.textContent);}};
    const state = {downloads: [], statuses: [], requests: [], createdUrls: 0, revokedUrls: 0};
    const context = {
        setTimeout: resolve => resolve(),
        console: {error(){}, warn(){}},
        fetch: async (url, init) => {
            state.requests.push(url);
            if (url.startsWith("/status/")) return {
                ok: outcome !== "failed",
                json: async () => ({done: true, outcome, status: "Status", review_details: details,
                    ...(outcome === "failed" ? {error: "Nyckeln avvisades."} : {})})
            };
            assert.equal(init?.cache, "no-store");
            const status = options.status ?? 200;
            const headers = new Map(Object.entries({
                "x-jbg-review-outcome": header,
                "content-type": docxType,
                "x-jbg-result-size": "123",
                ...options.headers
            }));
            return {status, ok: status >= 200 && status < 300,
                headers: {get: name => headers.get(name.toLowerCase()) ?? null,
                    has: name => headers.has(name.toLowerCase())},
                blob: async () => {
                    if (options.blobError) throw new Error("interrupted private transfer");
                    return {size: options.size ?? 123};
                }};
        },
        URL: {
            createObjectURL: () => {state.createdUrls++; return "blob:test";},
            revokeObjectURL: () => {state.revokedUrls++;}
        },
        document: {
            getElementById: name => ({reviewDetails: panel, reviewDetailsLines: list,
                reviewDetailsTitle: title, reviewDetailsMessage: intro})[name],
            createElement: tag => tag === "a" ? {click(){state.downloads.push(this.download);}} : {}
        },
        updateStatus: (message, style) => state.statuses.push({message, style})
    };
    vm.createContext(context);
    vm.runInContext(functions, context);
    await context.pollForResult("id", "sample.docx");
    return {...state, lines, open: panel.open, opened: panel.opened, kind: panel.dataset.kind,
        title: title.textContent, intro: intro.textContent, last: state.statuses.at(-1)};
}
(async () => {
    let result = await simulate("complete", complete);
    assert.deepEqual(result.downloads, ["sample_klarspråkad.docx"]);
    assert.equal(result.last.style, "status-success");
    assert.equal(result.opened, 0);
    assert.equal(result.lines.length, 0);
    result = await simulate("complete", null);
    assert.equal(result.last.style, "status-success");
    assert.equal(result.opened, 0);
    result = await simulate("partial", partial);
    assert.deepEqual(result.downloads, ["sample_delvis_klarspråkad.docx"]);
    assert.equal(result.last.style, "status-warning");
    assert.ok(result.lines.some(line => line.includes("1 av 4 delar")));
    assert.ok(result.lines.some(line => line.includes("Kvoten")));
    assert.ok(result.lines.some(line => line.includes("Hoppades över")));
    assert.equal(result.open, true);
    assert.equal(result.opened, 1);
    assert.equal(result.kind, "warning");
    assert.equal(result.title, "Delvis genomförd granskning");
    result = await simulate("failed", failed);
    assert.equal(result.requests.length, 1);
    assert.equal(result.downloads.length, 0);
    assert.equal(result.last.style, "status-error");
    assert.equal(result.opened, 1);
    assert.equal(result.kind, "error");
    assert.equal(result.title, "Granskningen misslyckades");
    assert.ok(result.lines.some(line => line.includes("Nyckeln avvisades")));
    result = await simulate("partial", null);
    assert.equal(result.last.style, "status-warning");
    assert.equal(result.opened, 1);
    assert.ok(result.lines[0].includes("saknas"));
    result = await simulate("partial", partial, "complete");
    assert.equal(result.downloads.length, 0);
    assert.equal(result.last.style, "status-error");
    assert.equal(result.opened, 1);
    assert.equal(result.title, "Resultatfilen kunde inte hämtas");
    result = await simulate("complete", complete, "partial");
    assert.equal(result.downloads.length, 0);
    assert.equal(result.last.style, "status-error");
    assert.equal(result.opened, 1);
    assert.equal(result.title, "Resultatfilen kunde inte hämtas");
    assert.ok(result.lines.some(line => line.includes("2 av 2 delar")));
    assert.equal(result.createdUrls, 0);
    for (const options of [
        {status: 206}, {status: 202}, {status: 404}, {status: 500},
        {headers: {"content-range": "bytes 0-122/999"}},
        {headers: {"content-type": docxType + "-not-word"}},
        {headers: {"content-type": "text/html"}},
        {headers: {"x-jbg-result-size": null}},
        {headers: {"x-jbg-result-size": "0"}},
        {headers: {"x-jbg-result-size": "123.5"}},
        {headers: {"x-jbg-result-size": "99999999999999999"}},
        {size: 0}, {size: 122}, {size: 124}, {blobError: true}
    ]) {
        result = await simulate("complete", complete, "complete", options);
        assert.equal(result.downloads.length, 0, JSON.stringify(options));
        assert.equal(result.createdUrls, 0);
        assert.equal(result.last.style, "status-error");
        assert.equal(result.title, "Resultatfilen kunde inte hämtas");
    }
    result = await simulate("complete", complete, "complete", {headers: {"content-type": docxType + "; charset=binary"}});
    assert.deepEqual(result.downloads, ["sample_klarspråkad.docx"]);
    assert.equal(result.createdUrls, 1);
    assert.equal(result.revokedUrls, 1);
    console.log("23 GUI outcome/download regression cases passed");
})().catch(error => {console.error(error); process.exitCode = 1;});
