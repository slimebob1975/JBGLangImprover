// Optional regression test: node tests/test_review_outcome_gui.cjs
// Execute the actual frontend script and form/button event handlers with a fake
// DOM and HTTP responses. No browser, network or third-party packages required.
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const assert = require("node:assert/strict");
const source = fs.readFileSync(path.join(__dirname, "../static/javascript/script.js"), "utf8");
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
const jobId = "00000000-0000-4000-8000-000000000001";
const unavailableCode = "download_result_unavailable";
let cases = 0;

function harness(outcome, details, header = outcome, initialOptions = {}) {
    const panel = {
        open: false, dataset: {}, opened: 0,
        showModal() {if (this.open) throw new Error("Duplicate dialog"); this.open = true; this.opened++;},
        close() {this.open = false;}
    };
    const title = {};
    const intro = {};
    const lines = [];
    const list = {replaceChildren(){lines.length = 0;}, append(item){lines.push(item.textContent);}};
    const state = {downloads: [], statuses: [], requests: [], createdUrls: 0, revokedUrls: 0, forms: 0};
    const nodes = {};
    function element(name, properties = {}) {
        const listeners = {};
        const attributes = {};
        const node = {
            disabled: false, hidden: false, textContent: "", value: "", listeners, attributes,
            addEventListener(type, cb) {listeners[type] = cb;},
            setAttribute(key, value) {attributes[key] = value;},
            removeAttribute(key) {delete attributes[key];}
        };
        Object.defineProperties(node, Object.getOwnPropertyDescriptors(properties));
        nodes[name] = node;
        return node;
    }
    const form = element("uploadForm");
    const button = element("button", {type: "submit", textContent: "Starta"});
    const inputs = [
        element("documentFile", {files: [{name: "sample.docx"}]}),
        element("apiKey", {value: "test-key"}),
        element("model", {value: "test-model"}),
        element("editablePrompt", {value: "Test instruction"}),
        element("editLevel", {value: "70"}),
        element("temperature", {value: "0.7"}),
        ...["includeMotivations", "globalReview", "includeAboutSection", "computeLix", "simpleMarking", "trackedChanges"]
            .map(name => element(name, {checked: false, value: name === "trackedChanges" ? "tracked" : ""}))
    ];
    element("spinner-container", {hidden: true});
    element("processingElapsed");
    element("processingDetail");
    element("processingLevel");
    element("editLevelDisplay", {textContent: "Noggrann"});
    element("status", {
        set textContent(value) {this._text = value; if (value) state.statuses.push({message: value, style: this.className});},
        get textContent() {return this._text || "";}
    });
    element("app-title");
    Object.assign(nodes, {reviewDetails: panel, reviewDetailsLines: list,
        reviewDetailsTitle: title, reviewDetailsMessage: intro});
    let options = initialOptions;
    let uploadOptions = initialOptions.upload ?? {};
    let statusOptions = initialOptions.poll ?? {};
    const context = {
        setTimeout: resolve => resolve(),
        setInterval: () => 1,
        clearInterval() {},
        performance: {now: () => 0},
        console: {error(){}, warn(){}, log(){}},
        localStorage: {getItem: () => null, setItem() {assert.fail("Unexpected browser persistence");}},
        sessionStorage: {setItem() {assert.fail("Unexpected browser persistence");}},
        FormData: class {
            constructor() {state.forms++;}
            append() {}
        },
        fetch: async (url, init) => {
            if (url === "/config") return {ok: true, json: async () => ({title: "Test", edit_level: {}})};
            if (url === "/me") return {ok: false};
            state.requests.push({url, method: init?.method || "GET"});
            if (url === "/upload/") {
                assert.equal(init?.method, "POST");
                if (uploadOptions.networkError) throw new Error("uncertain upload");
                const status = uploadOptions.status ?? 200;
                return {status, ok: status === 200,
                    json: async () => status === 200 ? {job_id: jobId, original_filename: "sample.docx"} :
                        {detail: {code: uploadOptions.code}}};
            }
            if (url === "/status/" + jobId) {
                assert.equal(init?.cache, "no-store");
                if (statusOptions.networkError) throw new Error("status network error");
                const status = statusOptions.status ?? (outcome === "failed" ? 500 : 200);
                return {status, ok: status < 300,
                    json: async () => statusOptions.body ??
                        ({done: true, outcome, status: "Status", review_details: details,
                            ...(outcome === "failed" ? {error: "Nyckeln avvisades."} : {})})};
            }
            assert.equal(url, "/download/" + jobId);
            assert.equal(init?.cache, "no-store");
            const attempt = options;
            if (attempt.wait) await attempt.wait;
            if (attempt.networkError) throw new Error("private network error");
            const status = attempt.status ?? 200;
            const headers = new Map(Object.entries({
                "x-jbg-review-outcome": attempt.header ?? header,
                "content-type": docxType,
                "x-jbg-result-size": "123",
                ...attempt.headers
            }));
            return {status, ok: status >= 200 && status < 300,
                headers: {get: name => headers.get(name.toLowerCase()) ?? null,
                    has: name => headers.has(name.toLowerCase())},
                json: async () => {
                    if (!attempt.errorCode) throw new Error("Not an application error");
                    return {error_code: attempt.errorCode, error: "private raw response text"};
                },
                blob: async () => {
                    if (attempt.blobError) throw new Error("interrupted private transfer");
                    return {size: attempt.size ?? 123};
                }};
        },
        URL: {
            createObjectURL: () => {state.createdUrls++; return "blob:test";},
            revokeObjectURL: () => {state.revokedUrls++;}
        },
        document: {
            addEventListener() {},
            getElementById: name => nodes[name] ?? null,
            querySelector: () => nodes.trackedChanges,
            createElement: tag => tag === "a" ? {click(){state.downloads.push(this.download);}} : {}
        }
    };
    vm.createContext(context);
    vm.runInContext(source, context);
    // The configuration fetch is mocked; initialize the form for submission.
    vm.runInContext("editLevelConfig = {}", context);

    const event = () => ({preventDefault() {}});
    return {
        submit: () => form.listeners.submit(event()),
        click: () => button.listeners.click(event()),
        close: () => panel.close(),
        setDownload: next => {options = next;},
        setUpload: next => {uploadOptions = next;},
        setStatus: next => {statusOptions = next;},
        snapshot: () => ({...state, lines, open: panel.open, opened: panel.opened, kind: panel.dataset.kind,
            title: title.textContent, intro: intro.textContent, last: state.statuses.at(-1),
            button: {type: button.type, text: button.textContent, disabled: button.disabled,
                busy: button.attributes["aria-busy"]},
            inputsLocked: inputs.every(input => input.disabled), spinnerHidden: nodes["spinner-container"].hidden})
    };
}
async function simulate(outcome, details, header = outcome, options = {}) {
    const h = harness(outcome, details, header, options);
    await h.submit();
    cases++;
    return h.snapshot();
}
function requestCount(result, prefix) {
    return result.requests.filter(request => request.url.startsWith(prefix)).length;
}
function assertReady(result, label) {
    assert.equal(result.button.type, "button");
    assert.equal(result.button.text, label);
    assert.equal(result.button.disabled, false);
    assert.equal(result.button.busy, undefined);
    assert.equal(result.inputsLocked, true);
    assert.equal(result.spinnerHidden, true);
}
(async () => {
    let result = await simulate("complete", complete);
    assert.deepEqual(result.downloads, ["sample_klarspråkad.docx"]);
    assert.equal(result.last.style, "status-success");
    assert.equal(result.opened, 0);
    assert.equal(result.lines.length, 0);
    assertReady(result, "Ladda ner igen");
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
    assertReady(result, "Ladda ner igen");
    result = await simulate("failed", failed);
    assert.equal(requestCount(result, "/upload/"), 1);
    assert.equal(requestCount(result, "/status/"), 1);
    assert.equal(requestCount(result, "/download/"), 0);
    assert.equal(result.button.disabled, true);
    assert.equal(result.button.type, "submit");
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
        assertReady(result, "Försök ladda ner igen");
    }
    result = await simulate("complete", complete, "complete", {headers: {"content-type": docxType + "; charset=binary"}});
    assert.deepEqual(result.downloads, ["sample_klarspråkad.docx"]);
    assert.equal(result.createdUrls, 1);
    assert.equal(result.revokedUrls, 1);
    // First automatic download followed by manual repeats: exactly one upload,
    // a single poll, and the same job/outcome/filename on every delivery.
    let h = harness("complete", complete);
    await h.submit();
    await h.click();
    await h.submit(); // A form submit/Enter must not start another review.
    await h.click();
    result = h.snapshot();
    assert.deepEqual(result.downloads, Array(3).fill("sample_klarspråkad.docx"));
    assert.deepEqual(result.requests.map(r => [r.method, r.url]),
        [["POST", "/upload/"], ["GET", "/status/" + jobId], ...Array(3).fill(["GET", "/download/" + jobId])]);
    assert.equal(result.forms, 1);
    assert.equal(result.opened, 0);
    assertReady(result, "Ladda ner igen");
    cases++;

    h = harness("partial", partial);
    await h.submit();
    h.close();
    await h.click();
    result = h.snapshot();
    assert.deepEqual(result.downloads, Array(2).fill("sample_delvis_klarspråkad.docx"));
    assert.equal(result.opened, 2);
    assert.equal(result.kind, "warning");
    assert.ok(result.lines.some(line => line.includes("1 av 4 delar")));
    assertReady(result, "Ladda ner igen");
    cases++;

    for (const options of [{networkError: true}, {size: 122}, {status: 206}, {status: 404}]) {
        h = harness("complete", complete, "complete", options);
        await h.submit();
        result = h.snapshot();
        assert.equal(result.downloads.length, 0);
        assertReady(result, "Försök ladda ner igen");
        h.close();
        h.setDownload({});
        await h.click();
        result = h.snapshot();
        assert.deepEqual(result.downloads, ["sample_klarspråkad.docx"]);
        assert.equal(result.open, false);
        assert.equal(result.last.style, "status-success");
        assert.equal(requestCount(result, "/upload/"), 1);
        assert.equal(requestCount(result, "/download/"), 2);
        assertReady(result, "Ladda ner igen");
        cases++;
    }

    // Double-click while a retry is in flight, plus a synthetic submit event.
    h = harness("complete", complete);
    await h.submit();
    let release;
    h.setDownload({wait: new Promise(resolve => {release = resolve;})});
    const pending = h.click();
    result = h.snapshot();
    assert.equal(result.button.disabled, true);
    assert.equal(result.button.text, "Laddar ner…");
    assert.equal(result.button.busy, "true");
    await h.click();
    await h.submit();
    assert.equal(requestCount(h.snapshot(), "/download/"), 2);
    release();
    await pending;
    assert.equal(h.snapshot().downloads.length, 2);
    assertReady(h.snapshot(), "Ladda ner igen");
    cases++;

    // Also guard the very first automatic delivery while the spinner is up.
    let releaseInitial;
    h = harness("complete", complete, "complete",
        {wait: new Promise(resolve => {releaseInitial = resolve;})});
    const initial = h.submit();
    for (let tick = 0; tick < 30 && requestCount(h.snapshot(), "/download/") === 0; tick++) {
        await Promise.resolve();
    }
    assert.equal(requestCount(h.snapshot(), "/download/"), 1);
    assert.equal(h.snapshot().button.disabled, true);
    assert.equal(h.snapshot().spinnerHidden, false);
    await h.click();
    await h.submit();
    assert.equal(requestCount(h.snapshot(), "/upload/"), 1);
    assert.equal(requestCount(h.snapshot(), "/download/"), 1);
    releaseInitial();
    await initial;
    assert.equal(h.snapshot().downloads.length, 1);
    assertReady(h.snapshot(), "Ladda ner igen");
    cases++;

    for (const firstSucceeded of [true, false]) {
        h = harness("complete", complete, "complete",
            firstSucceeded ? {} : {status: 404, errorCode: unavailableCode});
        await h.submit();
        if (firstSucceeded) {
            h.setDownload({status: 404, errorCode: unavailableCode});
            await h.click();
        }
        result = h.snapshot();
        assert.equal(result.button.type, "button");
        assert.equal(result.button.disabled, true);
        assert.equal(result.button.text, "Resultatfilen är inte tillgänglig");
        assert.equal(result.last.style, "status-error");
        assert.equal(result.title, "Resultatfilen är inte längre tillgänglig");
        assert.match(result.intro, /gallrats eller försvunnit/);
        assert.doesNotMatch(result.intro, /private raw response text/);
        const requests = result.requests.length;
        h.close();
        await h.click();
        await h.submit();
        assert.equal(h.snapshot().requests.length, requests);
        cases++;
    }

    // An expired publication may already be unavailable when polling.
    h = harness("complete", complete, "complete", {poll: {status: 404,
        body: {done: true, error_code: unavailableCode, error: "private raw response text"}}});
    await h.submit();
    result = h.snapshot();
    assert.equal(result.button.disabled, true);
    assert.equal(result.button.type, "button");
    assert.equal(requestCount(result, "/download/"), 0);
    assert.equal(result.title, "Resultatfilen är inte längre tillgänglig");
    cases++;

    // A real failed or uncertain job never becomes an upload/retry button.
    for (const [outcome, options] of [["failed", {}], ["complete", {upload: {networkError: true}}],
        ["complete", {poll: {networkError: true}}]]) {
        h = harness(outcome, failed, outcome, options);
        await h.submit();
        const before = h.snapshot().requests.length;
        await h.click();
        await h.submit();
        result = h.snapshot();
        assert.equal(result.requests.length, before);
        assert.equal(result.button.disabled, true);
        assert.equal(result.downloads.length, 0);
        assert.equal(result.spinnerHidden, true);
        cases++;
    }

    // Only the original known preflight rejection lets the form start afresh.
    h = harness("complete", complete, "complete", {upload: {status: 400, code: "openai_key_missing"}});
    await h.submit();
    result = h.snapshot();
    assert.equal(result.button.type, "submit");
    assert.equal(result.button.text, "Starta");
    assert.equal(result.button.disabled, false);
    assert.equal(result.inputsLocked, false);
    h.setUpload({});
    await h.submit();
    result = h.snapshot();
    assert.equal(requestCount(result, "/upload/"), 2);
    assert.equal(result.downloads.length, 1);
    assertReady(result, "Ladda ner igen");
    cases++;
    // 14B: invalid selection/override is a confirmed pre-job rejection.
    h = harness("complete", complete, "complete", {upload: {status: 400, code: "upload_prompt_invalid"}});
    await h.submit();
    result = h.snapshot();
    assert.equal(result.button.type, "submit");
    assert.equal(result.button.disabled, false);
    assert.equal(result.inputsLocked, false);
    assert.match(result.last.message, /12 000 tecken/);
    assert.equal(requestCount(result, "/status/"), 0);
    h.setUpload({});
    await h.submit();
    assertReady(h.snapshot(), "Ladda ner igen");
    cases++;
    console.log(`${cases} GUI outcome/download regression cases passed`);
})().catch(error => {console.error(error); process.exitCode = 1;});
