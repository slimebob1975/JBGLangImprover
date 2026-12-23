// Optional regression test: node tests/test_review_outcome_gui.cjs
// Execute the actual frontend script and form/button event handlers with a fake
// DOM and HTTP responses. No browser, network or third-party packages required.
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");
const assert = require("node:assert/strict");
const source = ["prompt-library.js", "prompt-editor.js", "script.js"]
    .map(name => fs.readFileSync(path.join(__dirname, "../static/javascript", name), "utf8")).join("\n");
const policyDir = path.join(__dirname, "../policy");
const manifest = JSON.parse(fs.readFileSync(path.join(policyDir, "review_prompts.json"), "utf8"));
const catalogFixture = {
    schema_version: manifest.schema_version, policy_version: manifest.policy_version,
    default_id: manifest.default_id, max_prompt_chars: 12000,
    variants: manifest.variants.map(({source, ...variant}) => {
        let text = fs.readFileSync(path.join(policyDir, source), "utf8");
        if (source === "prompt_policy.md") text = text.split("<!-- START_EDITABLE -->")[1].split("<!-- END_EDITABLE -->")[0];
        return {...variant, editable_prompt: text.replace(/\r\n?/g, "\n").trim()};
    })
};
const IAF = "iaf_standard", PILOT = "kommunikator_klarsprak";
const standard = id => catalogFixture.variants.find(v => v.id === id).editable_prompt;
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
let unexpectedStorageWrites = 0;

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
    const state = {storageWrites: [], exportBlobs: [], exportNames: [], downloads: [], statuses: [], requests: [], createdUrls: 0, revokedUrls: 0, forms: 0, submitted: [], catalogRequests: 0, focus: null};
    const nodes = {};
    function element(name, properties = {}) {
        const listeners = {};
        const attributes = {};
        const node = {
            disabled: false, hidden: false, textContent: "", value: "", listeners, attributes, dataset: {},
            children: [],
            replaceChildren(...children) {this.children = children;},
            focus() {state.focus = name;},
            addEventListener(type, cb) {listeners[type] = cb;},
            setAttribute(key, value) {attributes[key] = value;},
            removeAttribute(key) {delete attributes[key];}
        };
        Object.defineProperties(node, Object.getOwnPropertyDescriptors(properties));
        nodes[name] = node;
        return node;
    }
    const form = element("uploadForm");
    const button = element("button", {type: "submit", textContent: "Starta", disabled: true});
    const inputs = [
        element("documentFile", {files: [{name: "sample.docx"}]}),
        element("apiKey", {value: "test-key"}),
        element("model", {value: "test-model"}),
        element("promptVariant", {disabled: true}),
        element("editPromptButton", {disabled: true}),
        element("editLevel", {value: "70"}),
        element("temperature", {value: "0.7"}),
        ...["includeMotivations", "globalReview", "includeAboutSection", "computeLix", "simpleMarking", "trackedChanges"]
            .map(name => element(name, {checked: false, value: name === "trackedChanges" ? "tracked" : ""}))
    ];
    for (const name of ["promptVariantDescription", "promptVariantState", "promptEditorBase",
        "promptEditorCount", "promptEditorError", "promptEditorApply",
        "promptEditorReset", "promptEditorCancel", "promptSwitchMessage", "promptSwitchCancel",
        "promptSwitchConfirm", "promptLibraryPanel", "promptSavedSelect", "promptSavedName",
        "promptSavedLoad", "promptSavedDelete", "promptSavedSave", "promptSavedUpdate",
        "promptSavedImport", "promptSavedExport", "promptLibraryCount", "promptLibraryStatus",
        "promptLibraryConfirmTitle", "promptLibraryConfirmMessage", "promptLibraryConfirmApply",
        "promptLibraryConfirmCancel", "promptLibraryNameEntry", "promptNewName", "promptLibraryNameError"]) element(name);
    // Model a textarea whose value assignment and focus can leave the caret
    // and scrollbar at the end. Real layout is checked separately in the GUI.
    element("promptEditorText", {
        _value: "", selectionStart: 0, selectionEnd: 0, scrollTop: 0, scrollLeft: 0,
        get value() {return this._value;},
        set value(value) {
            this._value = value;
            this.selectionStart = this.selectionEnd = value.length;
        },
        focus() {
            state.focus = "promptEditorText";
            this.scrollTop = this.selectionStart ? 500 : 0;
        },
        setSelectionRange(start, end) {this.selectionStart = start; this.selectionEnd = end;}
    });
    element("promptSavedFile", {files: [], click() {}});
    for (const name of ["promptEditorDialog", "promptSwitchDialog", "promptLibraryConfirmDialog"]) {
        element(name, {open: false,
            showModal() {assert.equal(this.open, false); this.open = true;},
            close() {this.open = false; this.listeners.close?.();},
            getBoundingClientRect() {return {left: 20, right: 300, top: 20, bottom: 300};}});
    }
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
    const libraryKey = "klarsprakshjalpen.saved-prompts.v1";
    let storageRaw = initialOptions.storageRaw ?? null;
    let storageReadError = initialOptions.storageReadError, storageWriteError = initialOptions.storageWriteError;
    const context = {
        TextEncoder, TextDecoder, Blob, crypto: require("node:crypto").webcrypto,
        setTimeout: resolve => resolve(),
        setInterval: () => 1,
        clearInterval() {},
        performance: {now: () => 0},
        console: {error(){}, warn(){}, log(){}},
        localStorage: {
            getItem(key) {
                if (key !== libraryKey) return null;
                if (storageReadError) throw new Error("storage disabled");
                return storageRaw;
            },
            setItem(key, value) {
                assert.equal(key, libraryKey);
                if (!initialOptions.allowStorageWrites) {unexpectedStorageWrites++; assert.fail("Unexpected browser persistence");}
                if (storageWriteError) throw new Error("quota");
                state.storageWrites.push(value);
                storageRaw = value;
            }
        },
        sessionStorage: {setItem() {assert.fail("Unexpected browser persistence");}},
        FormData: class {
            constructor() {state.forms++; this.values = {};}
            append(name, value) {this.values[name] = value;}
        },
        fetch: async (url, init) => {
            if (url === "/config") return {ok: true, json: async () => ({title: "Test", edit_level: {}})};
            if (url === "/me") return {ok: false};
            if (url === "/review_prompts") {
                assert.equal(init?.cache, "no-store");
                state.catalogRequests++;
                const attempt = initialOptions.catalog ?? {};
                if (attempt.wait) await attempt.wait;
                if (attempt.networkError) throw new Error("Unreachable");
                const status = attempt.status ?? 200;
                return {status, ok: status === 200,
                    json: async () => attempt.body === undefined ? catalogFixture : attempt.body};
            }
            state.requests.push({url, method: init?.method || "GET"});
            if (url === "/upload/") {
                assert.equal(init?.method, "POST");
                state.submitted.push({...init.body.values});
                if (uploadOptions.wait) await uploadOptions.wait;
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
            createObjectURL: blob => {if (blob instanceof Blob) state.exportBlobs.push(blob); state.createdUrls++; return "blob:test";},
            revokeObjectURL: () => {state.revokedUrls++;}
        },
        document: {
            addEventListener() {},
            getElementById: name => nodes[name] ?? null,
            querySelector: () => nodes.trackedChanges,
            body: {appendChild() {}},
            createElement: tag => tag === "a" ? {remove() {}, click(){
                if (this.download.endsWith(".json")) state.exportNames.push(this.download);
                else state.downloads.push(this.download);
            }} : {}
        }
    };
    vm.createContext(context);
    vm.runInContext(source, context);
    // The configuration fetch is mocked; initialize the form for submission.
    vm.runInContext("editLevelConfig = {}", context);
    const ready = vm.runInContext("initPromptEditor()", context);

    const event = () => ({preventDefault() {}});
    function fire(name, type, extra = {}) {
        return nodes[name].listeners[type]?.({...event(), target: nodes[name], ...extra});
    }
    return {
        ready,
        submit: async () => {await ready; return form.listeners.submit(event());},
        submitNow: () => form.listeners.submit(event()),
        changePrompt: id => {nodes.promptVariant.value = id; fire("promptVariant", "change");},
        openEditor: () => fire("editPromptButton", "click"),
        edit: text => {nodes.promptEditorText.value = text; fire("promptEditorText", "input");},
        nameSaved: value => {nodes.promptNewName.value = value; fire("promptNewName", "input");},
        nameEnter: (isComposing = false) => fire("promptNewName", "keydown", {key: "Enter", isComposing}),
        selectSaved: value => {nodes.promptSavedSelect.value = value; fire("promptSavedSelect", "change");},
        saveNew: () => fire("promptSavedSave", "click"),
        loadSaved: () => fire("promptSavedLoad", "click"),
        updateSaved: () => fire("promptSavedUpdate", "click"),
        deleteSaved: () => fire("promptSavedDelete", "click"),
        confirmLibrary: () => fire("promptLibraryConfirmApply", "click"),
        cancelLibrary: () => fire("promptLibraryConfirmCancel", "click"),
        importFile: file => {nodes.promptSavedFile.files = [file]; return fire("promptSavedFile", "change");},
        exportLibrary: () => fire("promptSavedExport", "click"),
        setStorageRaw: raw => {storageRaw = raw;},
        setStorageWriteError: error => {storageWriteError = error;},
        scrollEditor: (top, left = 0) => {
            nodes.promptEditorText.scrollTop = top;
            nodes.promptEditorText.scrollLeft = left;
        },
        reset: () => fire("promptEditorReset", "click"),
        apply: () => fire("promptEditorApply", "click"),
        cancelEditor: () => fire("promptEditorCancel", "click"),
        confirmSwitch: () => fire("promptSwitchConfirm", "click"),
        cancelSwitch: () => fire("promptSwitchCancel", "click"),
        escape: name => fire(name, "cancel"),
        backdrop: (name, x = 0, y = 0, startOutside = true) => {
            fire(name, "pointerdown", {clientX: startOutside ? x : 50, clientY: startOutside ? y : 50});
            fire(name, "click", {clientX: x, clientY: y});
        },
        click: () => button.listeners.click(event()),
        close: () => panel.close(),
        setDownload: next => {options = next;},
        setUpload: next => {uploadOptions = next;},
        setStatus: next => {statusOptions = next;},
        snapshot: () => ({...state, storageRaw,
            library: {
                confirm: nodes.promptLibraryConfirmDialog.open,
                message: nodes.promptLibraryStatus.textContent, name: nodes.promptSavedName.textContent,
                namePrompt: !nodes.promptLibraryNameEntry.hidden, newName: nodes.promptNewName.value,
                nameError: nodes.promptLibraryNameError.textContent, confirmation: nodes.promptLibraryConfirmMessage.textContent,
                count: nodes.promptLibraryCount.textContent, selected: nodes.promptSavedSelect.value,
                options: nodes.promptSavedSelect.children.map(o => ({id: o.value, name: o.textContent})),
                saveDisabled: nodes.promptSavedSave.disabled, updateDisabled: nodes.promptSavedUpdate.disabled,
                loadDisabled: nodes.promptSavedLoad.disabled, importDisabled: nodes.promptSavedImport.disabled,
                exportDisabled: nodes.promptSavedExport.disabled
            }, lines, open: panel.open, opened: panel.opened, kind: panel.dataset.kind,
            title: title.textContent, intro: intro.textContent, last: state.statuses.at(-1),
            button: {type: button.type, text: button.textContent, disabled: button.disabled,
                busy: button.attributes["aria-busy"]},
            inputsLocked: inputs.every(input => input.disabled), spinnerHidden: nodes["spinner-container"].hidden,
            prompt: {
                id: nodes.promptVariant.value, options: nodes.promptVariant.children.map(option => ({value: option.value, label: option.textContent})),
                status: nodes.promptVariantState.textContent, kind: nodes.promptVariantState.dataset.kind,
                selectDisabled: nodes.promptVariant.disabled, editDisabled: nodes.editPromptButton.disabled,
                editorOpen: nodes.promptEditorDialog.open, switchOpen: nodes.promptSwitchDialog.open,
                switchMessage: nodes.promptSwitchMessage.textContent, base: nodes.promptEditorBase.textContent,
                draft: nodes.promptEditorText.value, error: nodes.promptEditorError.textContent,
                scrollTop: nodes.promptEditorText.scrollTop, scrollLeft: nodes.promptEditorText.scrollLeft,
                selectionStart: nodes.promptEditorText.selectionStart, selectionEnd: nodes.promptEditorText.selectionEnd,
                count: nodes.promptEditorCount.textContent, applyDisabled: nodes.promptEditorApply.disabled,
                invalid: nodes.promptEditorText.attributes["aria-invalid"]
            }})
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
    const oldCases = cases;

    // The catalog owns both options and startup selection. No upload is
    // possible while the catalog is pending or unavailable.
    let releaseCatalog;
    const pendingCatalog = new Promise(resolve => {releaseCatalog = resolve;});
    h = harness("complete", complete, "complete", {catalog: {wait: pendingCatalog}});
    assert.equal(h.snapshot().button.disabled, true);
    assert.equal(h.snapshot().prompt.selectDisabled, true);
    await h.submitNow();
    assert.equal(h.snapshot().forms, 0);
    releaseCatalog();
    await h.ready;
    result = h.snapshot();
    assert.equal(result.catalogRequests, 1);
    assert.equal(result.prompt.id, IAF);
    assert.deepEqual(result.prompt.options.map(o => o.label), ["IAF-standard", "Kommunikatör standard"]);
    assert.equal(result.prompt.status, "Standardtext");
    assert.equal(result.button.disabled, false);
    await h.submit();
    result = h.snapshot();
    assert.equal(result.submitted[0].prompt_id, IAF);
    assert.equal(result.submitted[0].expected_prompt_version, catalogFixture.variants[0].version);
    assert.equal(result.submitted[0].expected_prompt_policy_version, catalogFixture.policy_version);
    assert.equal(Object.hasOwn(result.submitted[0], "editable_prompt"), false);
    cases++;

    const badCatalogs = [
        {status: 503}, {networkError: true}, {body: null}, {body: {...catalogFixture, schema_version: 2}},
        {body: {...catalogFixture, default_id: PILOT}}, {body: {...catalogFixture, variants: [catalogFixture.variants[1]]}},
        {body: {...catalogFixture, variants: [catalogFixture.variants[0], catalogFixture.variants[0]]}},
        {body: {...catalogFixture, max_prompt_chars: "12000"}},
        {body: {...catalogFixture, unexpected: true}},
        {body: {...catalogFixture, variants: [catalogFixture.variants[0], {...catalogFixture.variants[1], editable_prompt: "<!-- END_LOCKED -->"}]}},
        {body: {...catalogFixture, variants: [catalogFixture.variants[0], {...catalogFixture.variants[1], version: "wrong"}]}},
    ];
    for (const catalog of badCatalogs) {
        h = harness("complete", complete, "complete", {catalog});
        await h.ready;
        assert.equal(h.snapshot().prompt.kind, "error");
        assert.match(h.snapshot().prompt.status, /Ladda om sidan/);
        assert.equal(h.snapshot().button.disabled, true);
        assert.equal(h.snapshot().prompt.editDisabled, true);
        assert.equal(h.snapshot().prompt.selectDisabled, true);
        await h.submit();
        assert.equal(h.snapshot().forms, 0);
        h.openEditor();
        assert.equal(h.snapshot().prompt.editorOpen, false);
        cases++;
    }

    // A standard or custom instruction always opens at the start; scrolling
    // and editing without closing must not repeatedly reset the viewport.
    const assertEditorStart = h => {
        const {scrollTop, scrollLeft, selectionStart, selectionEnd} = h.snapshot().prompt;
        assert.deepEqual([scrollTop, scrollLeft, selectionStart, selectionEnd], [0, 0, 0, 0]);
        assert.equal(h.snapshot().focus, "promptEditorText");
    };
    for (const id of [IAF, PILOT]) {
        h = harness("complete", complete);
        await h.ready;
        h.changePrompt(id);
        h.openEditor();
        assertEditorStart(h);
        assert.equal(h.snapshot().prompt.draft, standard(id));
        h.scrollEditor(300, 10);
        h.edit("Min instruktion.\n".repeat(100));
        assert.equal(h.snapshot().prompt.scrollTop, 300);
        assert.equal(h.snapshot().prompt.scrollLeft, 10);
        h.apply();
        h.openEditor();
        assertEditorStart(h);
        assert.equal(h.snapshot().prompt.draft, "Min instruktion.\n".repeat(100).trim());
        h.cancelEditor();
        cases++;
    }

    // Standard selection, draft isolation, all dismissal routes and focus.
    for (const cancel of ["button", "escape", "backdrop"]) {
        h = harness("complete", complete);
        await h.ready;
        h.changePrompt(PILOT);
        assert.equal(h.snapshot().prompt.id, PILOT);
        assert.equal(h.snapshot().prompt.switchOpen, false);
        h.openEditor();
        assert.match(h.snapshot().prompt.base, /Kommunikatör standard/);
        assert.equal(h.snapshot().prompt.draft, standard(PILOT));
        assert.equal(h.snapshot().focus, "promptEditorText");
        h.edit("Oanvänd egen text.");
        h.changePrompt(IAF); // Main selector is inert while the modal is open.
        assert.equal(h.snapshot().prompt.id, PILOT);
        assert.equal(h.snapshot().prompt.draft, "Oanvänd egen text.");
        await h.submitNow();
        assert.equal(h.snapshot().forms, 0);
        h.backdrop("promptEditorDialog", 50, 50); // dialog padding
        assert.equal(h.snapshot().prompt.editorOpen, true);
        h.backdrop("promptEditorDialog", 0, 0, false); // dragging outside
        assert.equal(h.snapshot().prompt.editorOpen, true);
        if (cancel === "button") h.cancelEditor();
        else if (cancel === "escape") h.escape("promptEditorDialog");
        else h.backdrop("promptEditorDialog");
        assert.equal(h.snapshot().prompt.editorOpen, false);
        assert.equal(h.snapshot().focus, "editPromptButton");
        assert.equal(h.snapshot().prompt.status, "Standardtext");
        h.openEditor();
        assert.equal(h.snapshot().prompt.draft, standard(PILOT));
        h.cancelEditor();
        await h.submit();
        assert.equal(h.snapshot().submitted[0].prompt_id, PILOT);
        assert.equal(Object.hasOwn(h.snapshot().submitted[0], "editable_prompt"), false);
        cases++;
    }

    h = harness("complete", complete);
    await h.ready;
    h.changePrompt(PILOT);
    h.openEditor();
    h.edit("  Mottagaranpassning.\r\nAnvänd tydliga verb.  ");
    h.apply();
    assert.equal(h.snapshot().prompt.kind, "custom");
    h.openEditor();
    assert.equal(h.snapshot().prompt.draft, "Mottagaranpassning.\nAnvänd tydliga verb.");
    h.reset();
    assert.equal(h.snapshot().prompt.draft, standard(PILOT));
    h.cancelEditor(); // Reset in an unapplied draft cannot change applied text.
    assert.equal(h.snapshot().prompt.kind, "custom");
    h.openEditor();
    assert.equal(h.snapshot().prompt.draft, "Mottagaranpassning.\nAnvänd tydliga verb.");
    h.reset();
    h.apply();
    assert.equal(h.snapshot().prompt.status, "Standardtext");
    assert.equal(h.snapshot().prompt.id, PILOT);
    cases++;

    // Applied customization may only be discarded after an explicit switch.
    for (const cancel of ["button", "escape", "backdrop", "confirm"]) {
        h = harness("complete", complete);
        await h.ready;
        h.openEditor();
        h.edit("Min instruktion");
        h.apply();
        h.changePrompt(PILOT);
        assert.equal(h.snapshot().prompt.switchOpen, true);
        assert.equal(h.snapshot().prompt.id, IAF);
        assert.match(h.snapshot().prompt.switchMessage, /IAF-standard.*Kommunikatör standard/);
        assert.equal(h.snapshot().focus, "promptSwitchCancel");
        await h.submitNow();
        assert.equal(h.snapshot().forms, 0);
        if (cancel === "button") h.cancelSwitch();
        else if (cancel === "escape") h.escape("promptSwitchDialog");
        else if (cancel === "backdrop") h.backdrop("promptSwitchDialog");
        else h.confirmSwitch();
        assert.equal(h.snapshot().prompt.switchOpen, false);
        assert.equal(h.snapshot().focus, "promptVariant");
        await h.submit();
        result = h.snapshot();
        if (cancel === "confirm") {
            assert.equal(result.prompt.id, PILOT);
            assert.equal(result.prompt.kind, "standard");
            assert.equal(Object.hasOwn(result.submitted[0], "editable_prompt"), false);
        } else {
            assert.equal(result.prompt.id, IAF);
            assert.equal(result.prompt.kind, "custom");
            assert.equal(result.submitted[0].editable_prompt, "Min instruktion");
        }
        cases++;
    }

    // Unicode code-point count, invalid draft rejection, and no truncation.
    h = harness("complete", complete);
    await h.ready;
    h.openEditor();
    for (const text of ["", " \r\n ", "x".repeat(12001), "😀".repeat(12001),
        "<!--  eNd_LoCkEd -->", "a\x00b", "a\ud800b"]) {
        h.edit(text);
        assert.equal(h.snapshot().prompt.applyDisabled, true);
        assert.equal(h.snapshot().prompt.invalid, "true");
        assert.ok(h.snapshot().prompt.error);
        h.apply();
        assert.equal(h.snapshot().prompt.editorOpen, true);
        assert.equal(h.snapshot().prompt.kind, "standard");
        cases++;
    }
    h.edit("😀".repeat(12000));
    assert.equal(h.snapshot().prompt.applyDisabled, false);
    assert.equal(h.snapshot().prompt.invalid, "false");
    assert.equal(h.snapshot().prompt.count.replace(/\s/g, ""), "12000/12000tecken");
    h.apply();
    await h.submit();
    assert.equal(h.snapshot().submitted[0].editable_prompt, "😀".repeat(12000));
    cases++;

    // While an upload is in flight, the approved state is immutable. A safe
    // stale rejection restores it, while success retains the one-review lock.
    let releaseUpload;
    const uploadWait = new Promise(resolve => {releaseUpload = resolve;});
    h = harness("complete", complete, "complete", {upload: {wait: uploadWait, status: 400, code: "upload_prompt_stale"}});
    await h.ready;
    h.changePrompt(PILOT);
    h.openEditor();
    h.edit("Godkänd instruktion");
    h.apply();
    const submitting = h.submit();
    for (let tick = 0; tick < 30 && h.snapshot().forms === 0; tick++) await Promise.resolve();
    assert.equal(h.snapshot().forms, 1);
    assert.equal(h.snapshot().prompt.selectDisabled, true);
    assert.equal(h.snapshot().prompt.editDisabled, true);
    h.changePrompt(IAF);
    h.openEditor();
    assert.equal(h.snapshot().prompt.id, PILOT);
    assert.equal(h.snapshot().prompt.editorOpen, false);
    await h.submitNow();
    assert.equal(h.snapshot().forms, 1);
    releaseUpload();
    await submitting;
    assert.equal(h.snapshot().prompt.selectDisabled, false);
    assert.equal(h.snapshot().prompt.editDisabled, false);
    assert.match(h.snapshot().last.message, /Ladda om sidan/);
    h.openEditor();
    assert.equal(h.snapshot().prompt.draft, "Godkänd instruktion");
    h.cancelEditor();
    h.setUpload({});
    await h.submit();
    assert.equal(h.snapshot().forms, 2);
    assert.equal(h.snapshot().submitted[1].prompt_id, PILOT);
    assert.equal(h.snapshot().submitted[1].editable_prompt, "Godkänd instruktion");
    assert.equal(h.snapshot().prompt.selectDisabled, true);
    h.openEditor();
    h.changePrompt(IAF);
    assert.equal(h.snapshot().prompt.editorOpen, false);
    assert.equal(h.snapshot().prompt.id, PILOT);
    await h.click();
    assert.equal(h.snapshot().forms, 2);
    assert.equal(h.snapshot().downloads.length, 2);
    cases++;

    // Each fresh page returns to IAF-standard; no prompt persistence.
    h = harness("complete", complete);
    await h.ready;
    assert.equal(h.snapshot().prompt.id, IAF);
    assert.equal(h.snapshot().prompt.status, "Standardtext");
    cases++;
    console.log(`${cases - oldCases} prompt editor regression cases passed`);
    const libraryStart = cases;
    const version = id => catalogFixture.variants.find(v => v.id === id).version;
    const record = (n, name = "Instruktion " + n, base_id = IAF, text = "Egen text") =>
        ({id: "p_" + n.toString(16).padStart(32, "0"), name, base_id, base_version: version(base_id), text});
    const envelope = instructions => ({format: "klarsprakshjalpen.saved-prompts", schema_version: 1, instructions});
    const raw = records => JSON.stringify(envelope(records));
    const file = value => {
        const bytes = new TextEncoder().encode(value);
        return {size: bytes.byteLength, arrayBuffer: async () => bytes.buffer};
    };
    const storage = h => JSON.parse(h.snapshot().storageRaw).instructions;
    const openLibrary = async (storageRaw = null, options = {}) => {
        const h = harness("complete", complete, "complete", {storageRaw, allowStorageWrites: true, ...options});
        await h.ready; h.openEditor(); return h;
    };

    // Save explicitly, but don't apply to the page; Cancel does not undo a
    // deliberate library write. The next fresh page is still IAF-standard.
    h = await openLibrary();
    assert.equal(h.snapshot().library.saveDisabled, true);
    assert.equal(h.snapshot().library.updateDisabled, true);
    assert.equal(h.snapshot().library.name, "Ej sparad");
    h.saveNew(); h.updateSaved();
    assert.equal(h.snapshot().library.confirm, false);
    h.edit("Min instruktion");
    assert.equal(h.snapshot().library.saveDisabled, false);
    assert.equal(h.snapshot().library.updateDisabled, true);
    h.saveNew();
    assert.equal(h.snapshot().library.confirm, true);
    assert.equal(h.snapshot().library.namePrompt, true);
    assert.equal(h.snapshot().focus, "promptNewName");
    assert.equal(h.snapshot().storageWrites.length, 0);
    h.nameSaved("Min profil");
    h.nameEnter(true);
    assert.equal(h.snapshot().storageWrites.length, 0);
    h.nameEnter();
    assert.equal(h.snapshot().library.confirm, false);
    assert.equal(h.snapshot().library.name, "Min profil");
    assert.equal(h.snapshot().library.saveDisabled, true);
    assert.equal(h.snapshot().library.updateDisabled, true);
    assert.equal(h.snapshot().storageWrites.length, 1);
    assert.equal(storage(h)[0].text, "Min instruktion");
    assert.equal(h.snapshot().prompt.kind, "standard");
    const savedRaw = h.snapshot().storageRaw, savedId = storage(h)[0].id;
    h.cancelEditor();
    assert.equal(h.snapshot().prompt.kind, "standard");
    h = await openLibrary(savedRaw);
    assert.equal(h.snapshot().prompt.id, IAF);
    assert.equal(h.snapshot().prompt.draft, standard(IAF));
    h.selectSaved(savedId); h.loadSaved();
    assert.equal(h.snapshot().prompt.draft, "Min instruktion");
    assert.equal(h.snapshot().library.name, "Min profil");
    assert.equal(h.snapshot().library.saveDisabled, true);
    assert.equal(h.snapshot().library.updateDisabled, true);
    h.apply();
    assert.equal(h.snapshot().prompt.status, "Anpassad: Min profil");
    await h.submit();
    assert.equal(h.snapshot().prompt.status, "Anpassad: Min profil");
    assert.equal(h.snapshot().submitted[0].editable_prompt, "Min instruktion");
    assert.equal(h.snapshot().submitted[0].prompt_id, IAF);
    assert.equal(h.snapshot().submitted[0].expected_prompt_version, version(IAF));
    assert.equal(Object.values(h.snapshot().submitted[0]).includes(savedId), false);
    assert.equal(Object.values(h.snapshot().submitted[0]).includes("Min profil"), false);
    assert.equal(h.snapshot().storageWrites.length, 0);
    h.openEditor();
    assert.equal(h.snapshot().prompt.editorOpen, false);
    cases++;

    // Reopening an applied, named instruction also starts at its first line.
    const longPersonal = record(1, "Lång instruktion", IAF, "Personlig text.\n".repeat(120).trim());
    h = await openLibrary(raw([longPersonal]));
    h.selectSaved(longPersonal.id); h.loadSaved();
    h.scrollEditor(600, 15);
    h.apply();
    h.openEditor();
    assertEditorStart(h);
    assert.equal(h.snapshot().prompt.draft, longPersonal.text);
    assert.equal(h.snapshot().library.name, longPersonal.name);
    assert.equal(h.snapshot().storageWrites.length, 0);
    h.cancelEditor();
    cases++;

    // A personal instruction may originate in the other built-in variant.
    const pilot = {...record(1, "Pilot", PILOT, "Egen pilottext"), base_version: "99.1"};
    h = await openLibrary(raw([pilot]));
    h.selectSaved(pilot.id); h.loadSaved();
    assert.match(h.snapshot().prompt.base, /Sparad med version 99.1/);
    assert.equal(h.snapshot().prompt.id, IAF);
    h.apply(); await h.submit();
    assert.equal(h.snapshot().submitted[0].prompt_id, PILOT);
    assert.equal(h.snapshot().submitted[0].expected_prompt_version, version(PILOT));
    assert.equal(h.snapshot().submitted[0].editable_prompt, pilot.text);
    assert.equal(h.snapshot().storageWrites.length, 0);
    cases++;

    // Names, duplicate detection (NFC and case), update/delete confirmation.
    h = await openLibrary(raw([record(1, "Åtgärd")]));
    h.edit("Anpassad text");
    h.saveNew();
    for (const name of ["", "a".repeat(61), "😀".repeat(61), "IAF-standard", "a\u0000b", "A\u030Atgärd"]) {
        h.nameSaved(name); h.confirmLibrary();
        assert.equal(h.snapshot().storageWrites.length, 0, name);
        assert.ok(h.snapshot().library.nameError);
        assert.equal(h.snapshot().library.confirm, true);
        cases++;
    }
    h.cancelLibrary();
    h.selectSaved(record(1).id); h.loadSaved(); h.confirmLibrary();
    assert.equal(h.snapshot().library.name, "Åtgärd");
    assert.equal(h.snapshot().library.updateDisabled, true);
    h.edit("Ändrad text");
    assert.equal(h.snapshot().library.updateDisabled, false);
    assert.equal(h.snapshot().library.saveDisabled, false);
    h.updateSaved();
    assert.equal(h.snapshot().library.confirm, true);
    h.cancelLibrary(); assert.equal(h.snapshot().storageWrites.length, 0);
    h.updateSaved(); h.confirmLibrary();
    assert.equal(storage(h)[0].name, "Åtgärd");
    assert.equal(storage(h)[0].text, "Ändrad text");
    assert.equal(storage(h)[0].id, record(1).id);
    h.deleteSaved(); h.escape("promptLibraryConfirmDialog");
    assert.equal(storage(h).length, 1);
    h.deleteSaved(); h.confirmLibrary();
    assert.equal(storage(h).length, 0);
    assert.equal(h.snapshot().prompt.draft, "Ändrad text");
    h.reset();
    assert.equal(h.snapshot().prompt.draft, standard(IAF));
    assert.equal(h.snapshot().storageWrites.length, 2);
    cases++;

    h = await openLibrary(raw([record(1)]));
    h.edit("Osparat"); h.selectSaved(record(1).id); h.loadSaved();
    assert.equal(h.snapshot().library.confirm, true);
    h.cancelLibrary(); assert.equal(h.snapshot().prompt.draft, "Osparat");
    h.loadSaved(); h.confirmLibrary();
    assert.equal(h.snapshot().prompt.draft, "Egen text");
    assert.equal(h.snapshot().storageWrites.length, 0);
    cases++;

    // Import confirmation and exact portable export; never apply imported data.
    h = await openLibrary(raw([record(1)]));
    h.edit("Osparad text");
    await h.importFile(file(raw([record(2, "<img onerror=alert(1)>", PILOT)])));
    assert.equal(h.snapshot().library.confirm, true);
    h.cancelLibrary();
    assert.equal(h.snapshot().storageWrites.length, 0);
    await h.importFile(file(raw([record(2, "<img onerror=alert(1)>", PILOT)])));
    h.confirmLibrary();
    assert.equal(storage(h).length, 2);
    assert.equal(h.snapshot().prompt.draft, "Osparad text");
    assert.equal(h.snapshot().prompt.id, IAF);
    h.exportLibrary();
    assert.deepEqual(JSON.parse(await h.snapshot().exportBlobs[0].text()), envelope(storage(h)));
    assert.deepEqual(h.snapshot().exportNames, ["Klarsprakshjalpen-promptinstruktioner.json"]);
    assert.equal(h.snapshot().revokedUrls, 1);
    cases++;

    const invalidImports = [
        "{", JSON.stringify({...envelope([record(2)]), format: "other-service"}),
        JSON.stringify({...envelope([record(2)]), schema_version: 2}),
        raw([record(2), record(2, "Different name")]),
        raw([record(2), record(3, "INSTRUKTION 2")]),
        raw([record(2), record(1, "Different name")]),
        raw([record(2), record(3, "INSTRUKTION 1")]),
        raw([{...record(2), base_id: "missing"}]),
        raw([{...record(2), base_version: "bad"}]),
        raw([{...record(2), api_key: "secret"}]),
        raw([record(2, "Name", IAF, "<!-- START_LOCKED -->")]),
        raw([record(2, "Name", IAF, "x".repeat(12001))]),
        raw([record(2, "x".repeat(61))]), raw([]),
        raw(Array.from({length: 20}, (_, i) => record(i + 2))),
        "x".repeat(1024 * 1024 + 1)
    ];
    for (const input of invalidImports) {
        h = await openLibrary(raw([record(1)]));
        await h.importFile(file(input));
        assert.equal(h.snapshot().library.confirm, false);
        assert.equal(h.snapshot().storageWrites.length, 0);
        assert.equal(storage(h).length, 1);
        assert.ok(h.snapshot().library.message);
        cases++;
    }
    h = await openLibrary(null);
    await h.importFile({size: 1, arrayBuffer: async () => Uint8Array.of(0xff).buffer});
    assert.equal(h.snapshot().library.confirm, false);
    assert.equal(h.snapshot().storageWrites.length, 0);
    cases++;
    h = await openLibrary(raw(Array.from({length:20}, (_,i)=>record(i+1))));
    assert.equal(h.snapshot().library.saveDisabled, true);
    assert.equal(h.snapshot().library.importDisabled, true);
    cases++;

    // A delayed file read cannot mutate a closed or subsequently opened draft.
    h = await openLibrary();
    let releaseRead;
    const bytes = new TextEncoder().encode(raw([record(2)]));
    const reading = h.importFile({size:bytes.length, arrayBuffer: () => new Promise(resolve => {releaseRead = resolve;})});
    h.cancelEditor(); h.openEditor();
    releaseRead(bytes.buffer); await reading;
    assert.equal(h.snapshot().library.confirm, false);
    assert.equal(h.snapshot().storageWrites.length, 0);
    cases++;

    // A second file supersedes the first, and a cross-tab change between
    // confirmation and commit never overwrites the newer storage.
    h = await openLibrary();
    const earlier = h.importFile({size:bytes.length, arrayBuffer: () => new Promise(resolve => {releaseRead = resolve;})});
    await h.importFile(file(raw([record(3)])));
    releaseRead(bytes.buffer); await earlier;
    assert.equal(h.snapshot().library.confirm, true);
    h.confirmLibrary();
    assert.equal(storage(h)[0].id, record(3).id);
    cases++;
    h = await openLibrary(raw([record(1)]));
    await h.importFile(file(raw([record(2)])));
    assert.equal(h.snapshot().library.confirm, true);
    h.setStorageRaw(raw([record(3)]));
    h.confirmLibrary();
    assert.equal(storage(h)[0].id, record(3).id);
    assert.equal(h.snapshot().storageWrites.length, 0);
    cases++;

    h = await openLibrary();
    h.edit("😀".repeat(12000)); h.saveNew(); h.nameSaved("😀".repeat(60)); h.confirmLibrary();
    assert.equal(storage(h)[0].name, "😀".repeat(60));
    assert.equal(storage(h)[0].text, "😀".repeat(12000));
    cases++;

    // Storage failures fail closed without disabling ordinary one-off edits.
    for (const [bad, opt] of [["{", {}], [null, {storageReadError:true}]]) {
        h = await openLibrary(bad, opt);
        assert.equal(h.snapshot().library.saveDisabled, true);
        assert.equal(h.snapshot().library.importDisabled, true);
        h.edit("Tillfälligt"); h.apply(); await h.submit();
        assert.equal(h.snapshot().submitted[0].editable_prompt, "Tillfälligt");
        assert.equal(h.snapshot().storageRaw, bad);
        assert.equal(h.snapshot().storageWrites.length, 0);
        cases++;
    }
    h = await openLibrary(raw([record(1)]), {storageWriteError:true});
    h.edit("Ny text"); h.saveNew(); h.nameSaved("New"); h.confirmLibrary();
    assert.equal(h.snapshot().library.confirm, true);
    assert.ok(h.snapshot().library.nameError);
    assert.equal(storage(h).length, 1);
    assert.equal(h.snapshot().library.count, "(1/20)");
    assert.equal(h.snapshot().storageWrites.length, 0);
    h.setStorageWriteError(false);
    h.setStorageRaw(raw([record(2)]));
    h.confirmLibrary();
    assert.equal(storage(h)[0].id, record(2).id);
    assert.equal(h.snapshot().storageWrites.length, 0);
    assert.match(h.snapshot().library.nameError, /annan flik/);
    cases++;
    // A name popup can be cancelled by button, Escape, backdrop or
    // closing the editor; none of those paths persist or apply the draft.
    for (const close of [h => h.cancelLibrary(), h => h.escape("promptLibraryConfirmDialog"),
        h => h.backdrop("promptLibraryConfirmDialog"), h => h.cancelEditor()]) {
        h = await openLibrary();
        h.edit("Ny instruktion"); h.saveNew(); h.nameSaved("Eget namn");
        h.apply(); h.reset(); // the underlying modal is not actionable
        assert.equal(h.snapshot().prompt.draft, "Ny instruktion");
        close(h);
        assert.equal(h.snapshot().library.confirm, false);
        assert.equal(h.snapshot().storageWrites.length, 0);
        assert.equal(h.snapshot().prompt.kind, "standard");
        if (h.snapshot().prompt.editorOpen) {
            assert.equal(h.snapshot().prompt.draft, "Ny instruktion");
            h.saveNew();
            assert.equal(h.snapshot().library.newName, "");
        }
        cases++;
    }

    // Reverting changes disables both actions; an unlinked one-off edit
    // already applied with Klar is still saveable after reopening.
    h = await openLibrary();
    h.edit("  " + standard(IAF) + "  ");
    assert.equal(h.snapshot().library.saveDisabled, true);
    h.edit("Ny text"); assert.equal(h.snapshot().library.saveDisabled, false);
    h.edit(standard(IAF)); assert.equal(h.snapshot().library.saveDisabled, true);
    h.edit("Ny text"); h.apply(); h.openEditor();
    assert.equal(h.snapshot().library.saveDisabled, false);
    assert.equal(h.snapshot().library.updateDisabled, true);
    h.saveNew(); h.nameSaved("Sparad efter Klar"); h.confirmLibrary();
    h.edit("Ändring efter sparning");
    assert.equal(h.snapshot().library.updateDisabled, false);
    h.edit("Ny text");
    assert.equal(h.snapshot().library.updateDisabled, true);
    assert.equal(h.snapshot().library.saveDisabled, true);
    h.reset();
    assert.equal(h.snapshot().library.name, "Ej sparad");
    assert.equal(h.snapshot().library.saveDisabled, true);
    assert.equal(h.snapshot().library.updateDisabled, true);
    cases++;

    // A highlighted but not loaded record cannot redirect Update. Save as
    // a new name maintains the existing record and links the new draft.
    h = await openLibrary(raw([record(1), record(2)]));
    h.selectSaved(record(1).id); h.loadSaved();
    h.selectSaved(record(2).id);
    assert.equal(h.snapshot().library.name, record(1).name);
    h.edit("Ändrad text"); h.updateSaved();
    assert.match(h.snapshot().library.confirmation, /Instruktion 1/);
    h.confirmLibrary();
    assert.equal(storage(h)[0].text, "Ändrad text");
    assert.equal(storage(h)[1].text, "Egen text");
    h.edit("Ny kopia"); h.saveNew();
    h.nameSaved("Ny kopia"); h.confirmLibrary();
    assert.equal(storage(h).length, 3);
    assert.equal(storage(h)[0].text, "Ändrad text");
    assert.equal(h.snapshot().library.name, "Ny kopia");
    assert.equal(h.snapshot().library.saveDisabled, true);
    assert.equal(h.snapshot().library.updateDisabled, true);
    cases++;

    // A slow import is cancelled by opening the name dialog, even if the
    // dialog has been dismissed before the file read resolves.
    h = await openLibrary();
    const pendingRead = h.importFile({size:bytes.length, arrayBuffer: () => new Promise(resolve => {releaseRead = resolve;})});
    h.edit("Ny text"); h.saveNew(); h.cancelLibrary();
    releaseRead(bytes.buffer); await pendingRead;
    assert.equal(h.snapshot().library.confirm, false);
    assert.equal(h.snapshot().storageWrites.length, 0);
    cases++;

    // The main form displays the applied name, not merely a saved,
    // highlighted or loaded draft. Names never enter submitted form data.
    h = await openLibrary(raw([record(1, "<img onerror=alert(1)>"), record(2)]));
    h.selectSaved(record(1).id); h.loadSaved();
    assert.equal(h.snapshot().prompt.status, "Standardtext");
    h.apply();
    assert.equal(h.snapshot().prompt.status, "Anpassad: <img onerror=alert(1)>");
    h.openEditor(); h.selectSaved(record(2).id); h.loadSaved();
    assert.equal(h.snapshot().prompt.status, "Anpassad: <img onerror=alert(1)>");
    h.cancelEditor();
    assert.equal(h.snapshot().prompt.status, "Anpassad: <img onerror=alert(1)>");
    h.openEditor(); h.edit("Ändrad text"); h.apply();
    assert.equal(h.snapshot().prompt.status, "Anpassad: <img onerror=alert(1)> (ändrad)");
    h.openEditor(); h.updateSaved(); h.confirmLibrary();
    assert.equal(h.snapshot().prompt.status, "Anpassad: <img onerror=alert(1)> (ändrad)");
    h.apply();
    assert.equal(h.snapshot().prompt.status, "Anpassad: <img onerror=alert(1)>");
    await h.submit();
    assert.equal(h.snapshot().submitted[0].editable_prompt, "Ändrad text");
    assert.equal(Object.values(h.snapshot().submitted[0]).includes("<img onerror=alert(1)>"), false);
    cases++;

    h = await openLibrary();
    h.edit("Min tillfälliga text"); h.apply();
    assert.equal(h.snapshot().prompt.status, "Anpassad instruktion");
    h.openEditor(); h.saveNew(); h.nameSaved("Min profil"); h.confirmLibrary();
    assert.equal(h.snapshot().prompt.status, "Anpassad instruktion");
    h.apply(); assert.equal(h.snapshot().prompt.status, "Anpassad: Min profil");
    h.openEditor(); h.reset(); h.cancelEditor();
    assert.equal(h.snapshot().prompt.status, "Anpassad: Min profil");
    h.openEditor(); h.reset(); h.apply();
    assert.equal(h.snapshot().prompt.status, "Standardtext");
    cases++;

    h = await openLibrary(raw([record(1)]));
    h.selectSaved(record(1).id); h.loadSaved(); h.apply();
    h.openEditor(); h.deleteSaved(); h.confirmLibrary();
    // Removing the library record doesn't change the applied snapshot.
    assert.equal(h.snapshot().prompt.status, "Anpassad: Instruktion 1");
    h.apply();
    assert.equal(h.snapshot().prompt.status, "Anpassad instruktion");
    assert.equal(h.snapshot().prompt.kind, "custom");
    cases++;

    h = await openLibrary(raw([record(1, "Äldre sparad standard", IAF, standard(IAF))]));
    h.selectSaved(record(1).id); h.loadSaved(); h.apply();
    assert.equal(h.snapshot().prompt.status, "Anpassad: Äldre sparad standard");
    await h.submit();
    assert.equal(Object.hasOwn(h.snapshot().submitted[0], "editable_prompt"), false);
    assert.equal(Object.values(h.snapshot().submitted[0]).includes("Äldre sparad standard"), false);
    cases++;

    h = await openLibrary(raw([record(1)]));
    h.selectSaved(record(1).id); h.loadSaved(); h.apply();
    h.changePrompt(PILOT); h.cancelSwitch();
    assert.equal(h.snapshot().prompt.status, "Anpassad: Instruktion 1");
    h.changePrompt(PILOT); h.confirmSwitch();
    assert.equal(h.snapshot().prompt.status, "Standardtext");
    cases++;

    assert.equal(unexpectedStorageWrites, 0);
    console.log(`${cases - libraryStart} personal prompt library regression cases passed`);
})().catch(error => {console.error(error); process.exitCode = 1;});
