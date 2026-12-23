const configReady = fetch("/config")
  .then(res => {
    if (!res.ok) throw new Error("Config request failed");
    return res.json();
  })
  .then(data => {
    document.title = data.title;
    document.getElementById("app-title").innerText = data.title;
    showVersion(data.version);
    return data.edit_level;
  })
  .catch(err => {
    console.warn("Kunde inte hämta bearbetningsnivåer:", err);
    return null;
  });

// Version, commit och miljö under rubriken, t.ex. "Version 1.0.0 · a1b2c3d (dev)".
// Commit länkar till GitHub när adressen är känd. Texten sätts som ren text.
function showVersion(version) {
  const line = document.getElementById("versionDisplay");
  if (!line || !version || !version.version) return;
  line.textContent = `Version ${version.version}`;
  if (version.commit_short) {
    line.append(" · ");
    if (version.commit_url) {
      const link = document.createElement("a");
      link.href = version.commit_url;
      link.target = "_blank";
      link.rel = "noopener noreferrer";
      link.textContent = version.commit_short;
      link.title = `Commit ${version.commit}${version.branch ? " på grenen " + version.branch : ""}`;
      line.append(link);
    } else {
      line.append(version.commit_short);
    }
  }
  line.append(` (${version.environment})`);
  line.hidden = false;
}

// Visa inloggad användare (Azure App Service-inloggning). Utan inloggning,
// t.ex. vid lokal körning, visas "okänd användare" som i systertjänsten.
// Om anropet misslyckas förblir raden dold, så att ett fel syns som en
// saknad rad och inte som en okänd användare.
fetch("/me")
  .then(res => (res.ok ? res.json() : null))
  .then(data => {
    const label = document.getElementById("userDisplay");
    if (data && label) {
      label.textContent = `Inloggad som: ${data.user || "okänd användare"}`;
      label.hidden = false;
    }
  })
  .catch(err => console.warn("Kunde inte hämta användarinformation:", err));

// The API owns the profile boundaries and descriptions.
let editLevelConfig = null;
function getEditLevelProfile(level) {
    return editLevelConfig.profiles.find(profile => level <= profile.max_level);
}

async function initEditLevel() {
    const slider = document.getElementById("editLevel");
    const display = document.getElementById("editLevelDisplay");
    const description = document.getElementById("editLevelDescription");
    const tooltipValue = document.getElementById("editLevelTooltipValue");
    if (!slider || !display || !description || !tooltipValue) return;
    editLevelConfig = await configReady;
    if (!editLevelConfig) {
        display.textContent = "Ej tillgänglig";
        return;
    }
    slider.min = editLevelConfig.min;
    slider.max = editLevelConfig.max;
    slider.value = editLevelConfig.default;
    slider.disabled = false;
    function update() {
        const {name, description: text} = getEditLevelProfile(Number(slider.value));
        display.textContent = name;
        tooltipValue.textContent = `${slider.value} av ${editLevelConfig.max} – ${name}`;
        description.textContent = text;
        slider.setAttribute("aria-valuetext", tooltipValue.textContent);
    }
    const container = slider.closest(".edit-level-slider");
    slider.addEventListener("input", update);
    if (container) {
        container.addEventListener("pointerenter", () => container.classList.remove("tooltip-dismissed"));
        slider.addEventListener("focus", () => container.classList.remove("tooltip-dismissed"));
        slider.addEventListener("input", () => container.classList.remove("tooltip-dismissed"));
        document.addEventListener("keydown", event => {
            if (event.key === "Escape") container.classList.add("tooltip-dismissed");
        });
    }
    update();
}

// Load saved API key from localStorage on page load
document.addEventListener("DOMContentLoaded", () => {
    initEditLevel();
    const savedKey = localStorage.getItem("openai_api_key");
    if (savedKey) {
      document.getElementById("apiKey").value = savedKey;
    }

    const temperatureSlider = document.getElementById("temperature");
    const tempDisplay = document.getElementById("tempDisplay");
    const modelSelect = document.getElementById("model");

    // Reagera när modellen ändras
    if (modelSelect) {
        modelSelect.addEventListener("change", applyTemperaturePolicy);
        applyTemperaturePolicy();
    }

    // Initiera rätt läge vid sidladdning
    applyTemperaturePolicy(modelSelect, temperatureSlider, tempDisplay);

    if (temperatureSlider && tempDisplay) {
        temperatureSlider.addEventListener("input", function () {
            tempDisplay.textContent = this.value;
        });
    }

    // Fetch editable prompt
    fetch('/get_editable_prompt/')
    .then(response => {
        if (!response.ok) throw new Error("Prompt catalog unavailable");
        return response.json();
    })
    .then(data => {
        if (typeof data.editable_prompt !== "string") throw new Error("Invalid prompt response");
        document.getElementById("editablePrompt").value = data.editable_prompt;
    })
    .catch(() => {
        console.error("Failed to fetch editable prompt.");
    });
  });

function applyTemperaturePolicy() {
    console.log('applytemperaturePolicy')

     // Get fresh references to get rid of scope problems
    const modelSelect       = document.getElementById("model");
    const temperatureSlider = document.getElementById("temperature");
    const tempDisplay       = document.getElementById("tempDisplay");

    if (!modelSelect || !temperatureSlider || !tempDisplay) return;
    console.log('Not fast return')

    const isGPT5 = modelSelect.value.startsWith("gpt-5");
    if (isGPT5) {
        console.log('model choice was gpt-5-based')
        // Lås till 1 för GPT-5-modeller
        temperatureSlider.value = "1";
        tempDisplay.textContent = "1";
        temperatureSlider.disabled = true;
        temperatureSlider.setAttribute("aria-disabled", "true");
        temperatureSlider.title = "Låst till 1 för GPT-5-modeller";
    } else {
        console.log('model choice was not gpt-5-based')
        // Återställ för övriga modeller
        temperatureSlider.disabled = false;
        temperatureSlider.removeAttribute("aria-disabled");
        temperatureSlider.title = "";
        temperatureSlider.value = "0.7";
        tempDisplay.textContent = "0.7";
    }
}

// Only application-owned codes (and their assigned HTTP statuses) are
// trusted as a rejection before a job was created. Never display raw
// response text or unlock an uncertain/running job.
const uploadRejectionMessages = {
    openai_key_missing: [400, "Ange en OpenAI API-nyckel."],
    openai_model_missing: [400, "Välj en språkmodell."],
    openai_key_rejected: [400, "OpenAI godkände inte API-nyckeln. Kontrollera nyckeln."],
    openai_model_unavailable: [400, "OpenAI gav inte åtkomst till vald modell eller modellinformationen. Kontrollera nyckelns behörighet eller välj en annan modell."],
    openai_quota: [429, "OpenAI-kontots tillgängliga kvot är förbrukad. Kontrollera fakturering och budget."],
    openai_rate_limit: [429, "OpenAI begränsar antalet anrop just nu. Försök igen om en stund."],
    openai_connection: [503, "Kunde inte nå OpenAI i tid. Försök igen om en stund."],
    openai_unavailable: [503, "OpenAI är tillfälligt otillgängligt. Försök igen om en stund."],
    openai_check_failed: [503, "Kunde inte kontrollera API-nyckeln och modellen. Kontrollera inställningarna och försök igen."],
    upload_file_invalid: [400, "Välj en giltig Word-fil (.docx)."],
    upload_settings_invalid: [400, "Kontrollera inställningarna för granskningen."],
    upload_form_invalid: [422, "Kontrollera filen och inställningarna för granskningen."],
    upload_prompt_invalid: [400, "Promptvalet eller instruktionen är ogiltig. Kontrollera valet, längden (högst 12 000 tecken) och eventuella otillåtna markörer."],
    upload_unavailable: [503, "Tjänsten kan inte förbereda språkgranskningen just nu. Försök igen senare."],
};

async function readUploadRejection(response) {
    if (![400, 422, 429, 503].includes(response.status)) return "";
    try {
        const code = (await response.json())?.detail?.code;
        if (typeof code !== "string" || !Object.hasOwn(uploadRejectionMessages, code)) return "";
        const [status, message] = uploadRejectionMessages[code];
        return status === response.status ? message : "";
    } catch {
        return "";
    }
}

// Only the current page/tab remembers a completed job. Nothing here is
// written to browser storage. Once a review may have started, a submit
// event must never start another review (including Enter in the form).
let reviewStarted = false;
let currentResult = null;
let downloadInProgress = false;
const resultUnavailableMessage = "Resultatfilen är inte längre tillgänglig. Den kan ha gallrats eller försvunnit. Ladda om sidan för att starta en ny granskning.";

document.getElementById("button").addEventListener("click", async event => {
    if (!currentResult) return; // Normal submit button before the first review.
    event.preventDefault();
    await downloadCurrentResult();
});

document.getElementById("uploadForm").addEventListener("submit", async (e) => {
    e.preventDefault();
    if (reviewStarted) return;

    const fileInput = document.getElementById("documentFile");
    const file = fileInput.files[0];
    const apiKey = document.getElementById("apiKey").value.trim();
    const model = document.getElementById("model").value;
    const editablePrompt = document.getElementById("editablePrompt").value.trim();
    const temperature = parseFloat(document.getElementById("temperature").value);
    const includeMotivations = document.getElementById("includeMotivations").checked;
    const docxMode = document.querySelector('input[name="docxMode"]:checked').value;
    const includeAboutSection = document.getElementById("includeAboutSection").checked;
    const computeLix = document.getElementById("computeLix").checked;
    const globalReview = document.getElementById("globalReview").checked;

    if (!file || !apiKey) {
        updateStatus("❌ Du måste välja en fil och ange din API-nyckel.", "status-error");
        return;
    }

    if (!editLevelConfig) {
        updateStatus("Bearbetningsnivåerna kunde inte laddas. Ladda om sidan.", "status-error");
        return;
    }

    reviewStarted = true;
    const restoreRejectedUpload = lockUI();
    startProcessing();

    const formData = new FormData();
    formData.append("file", file);
    formData.append("api_key", apiKey);
    formData.append("model", model);
    formData.append("editable_prompt", editablePrompt);
    if (editLevelConfig) formData.append("edit_level", document.getElementById("editLevel").value);
    formData.append("temperature", temperature);
    formData.append("include_motivations", includeMotivations);
    formData.append("docx_mode", docxMode);
    formData.append("include_about_section", includeAboutSection);
    formData.append("compute_lix", computeLix);
    formData.append("global_review", globalReview);

    try {
        const res = await fetch("/upload/", {
            method: "POST",
            body: formData
        });

        if (!res.ok) {
            const message = await readUploadRejection(res);
            if (message) {
                restoreRejectedUpload();
                reviewStarted = false;
                updateStatus(message + " Ingen språkgranskning startades.", "status-error");
                return;
            }
            throw new Error(`Upload failed: ${res.status}`);
        }
        const { job_id, original_filename } = await res.json();
        if (!job_id || !original_filename) throw new Error("Invalid upload response");
        await pollForResult(job_id, original_filename);

    } catch (err) {
        console.error(err);
        updateStatus("❌ Tekniskt fel vid överföring.", "status-error");
    } finally {
        stopProcessing();
    }
});

function setDownloadButton(label, disabled, title) {
    const button = document.getElementById("button");
    button.type = "button"; // Never a submit button after review completion.
    button.textContent = label;
    button.disabled = disabled;
    button.title = title;
}

function markResultUnavailable() {
    currentResult = null;
    setDownloadButton("Resultatfilen är inte tillgänglig", true, resultUnavailableMessage);
}

function showResultUnavailable(details, outcome) {
    updateStatus(resultUnavailableMessage, "status-error");
    showReviewDetails(details, outcome, {downloadFailed: true, unavailable: true});
}

async function downloadCurrentResult() {
    if (!currentResult || downloadInProgress) return;
    downloadInProgress = true; // Set synchronously before any await.
    const {jobId, originalFilename, outcome, details} = currentResult;
    const button = document.getElementById("button");
    setDownloadButton("Laddar ner…", true, "Hämtar det färdiga resultatet.");
    button.setAttribute("aria-busy", "true");
    const dialog = document.getElementById("reviewDetails");
    if (dialog.open) dialog.close();
    updateStatus(outcome === "partial" ? "Hämtar delvis granskat dokument…" : "Hämtar resultatfilen…", "status-info");

    let delivery = "retry";
    try {
        delivery = await downloadResult(jobId, originalFilename, outcome, details);
    } finally {
        downloadInProgress = false;
        button.removeAttribute("aria-busy");
        if (delivery === "unavailable") {
            markResultUnavailable();
        } else {
            setDownloadButton(delivery === "downloaded" ? "Ladda ner igen" : "Försök ladda ner igen",
                false, "Hämta samma dokument utan ny språkgranskning. Resultatet sparas i högst 24 timmar från publicering.");
        }
    }
}

// Poll sequentially so slow responses cannot trigger duplicate downloads.
async function pollForResult(jobId, originalFilename) {
    let consecutiveFailures = 0;
    while (true) {
        await new Promise(resolve => setTimeout(resolve, 5000));
        try {
            const res = await fetch(`/status/${jobId}`, {cache: "no-store"});
            const data = await res.json();
            if (res.status === 404 && data.error_code === "download_result_unavailable") {
                markResultUnavailable();
                showResultUnavailable(null, null);
                return;
            }
            if (data.error) {
                updateStatus(data.status || "Ett fel uppstod vid språkgranskningen.", "status-error");
                showReviewDetails(data.review_details, "failed", {message: data.status});
                return;
            }
            if (!res.ok || typeof data.done !== "boolean") {
                throw new Error("Invalid status response");
            }
            if (data.done && !["complete", "partial"].includes(data.outcome)) {
                throw new Error("Unknown review outcome");
            }
            consecutiveFailures = 0;
            if (data.done) {
                currentResult = {jobId, originalFilename, outcome: data.outcome, details: data.review_details};
                await downloadCurrentResult();
                return;
            }
            updateStatus(data.status || "Dokumentet granskas och bearbetas.", "status-info");
        } catch (err) {
            console.warn("Misslyckades med att hämta status");
            if (++consecutiveFailures >= 3) {
                updateStatus("Kunde inte hämta status. Bearbetningen kan fortfarande pågå på servern.", "status-error");
                return;
            }
            updateStatus("Kontakten med tjänsten bröts. Försöker igen…", "status-info");
        }
    }
}

async function downloadResult(jobId, originalFilename, outcome, details) {
    let objectUrl = null;
    try {
        if (!["complete", "partial"].includes(outcome)) throw new Error("Unexpected review outcome");
        const response = await fetch(`/download/${jobId}`, {cache: "no-store"});
        // An authoritative 404 is terminal for this result, but a proxy's
        // arbitrary 404 page or a network/transfer error remains retryable.
        if (response.status === 404) {
            let code = null;
            try { code = (await response.json())?.error_code; } catch {}
            if (code === "download_result_unavailable") {
                showResultUnavailable(details, outcome);
                return "unavailable";
            }
        }
        const type = (response.headers.get("content-type") || "").split(";", 1)[0].trim().toLowerCase();
        if (response.status !== 200 || !response.ok || response.headers.has("Content-Range") ||
            type !== "application/vnd.openxmlformats-officedocument.wordprocessingml.document") {
            throw new Error("Invalid download response");
        }
        if (response.headers.get("X-JBG-Review-Outcome") !== outcome) {
            throw new Error("Unexpected review outcome");
        }
        // Application-defined byte count describes the decoded DOCX even if
        // a proxy changes HTTP transfer/content encoding. Reject missing,
        // malformed, empty or short/long bodies before creating a download.
        const sizeHeader = response.headers.get("X-JBG-Result-Size");
        const expectedSize = Number(sizeHeader);
        if (!/^[1-9][0-9]*$/.test(sizeHeader || "") || !Number.isSafeInteger(expectedSize)) {
            throw new Error("Invalid result size");
        }
        const blob = await response.blob();
        if (blob.size !== expectedSize) throw new Error("Incomplete result body");
        const a = document.createElement("a");
        objectUrl = URL.createObjectURL(blob);
        a.href = objectUrl;

        const extension = originalFilename.slice(originalFilename.lastIndexOf("."));
        const base = originalFilename.slice(0, originalFilename.lastIndexOf("."));
        const partial = outcome === "partial";
        a.download = `${base}${partial ? "_delvis_klarspråkad" : "_klarspråkad"}${extension}`;

        a.click();

        if (partial) {
            updateStatus("Delvis granskat dokument laddades ner. Alla delar kunde inte granskas.", "status-warning");
            showReviewDetails(details, outcome);
        } else {
            updateStatus("✅ Färdig! Filen laddades ner.", "status-success");
        }
        return "downloaded";
    } catch (err) {
        // Do not surface exception/response text or a potentially sensitive URL.
        console.warn("Download failed");
        updateStatus("❌ Kunde inte hämta resultatfil. Försök igen.", "status-error");
        showReviewDetails(details, outcome, {downloadFailed: true});
        return "retry";
    } finally {
        // Allow the browser time to consume the URL, then release it. This is
        // not a retry cache and does not persist the document anywhere.
        if (objectUrl !== null) setTimeout(() => URL.revokeObjectURL(objectUrl), 60000);
    }
}

// Use textContent, never insert the server response as HTML.
function showReviewDetails(details, outcome, {downloadFailed = false, unavailable = false, message = ""} = {}) {
    // Successful full reviews need only the ordinary green status line.
    if (outcome === "complete" && !downloadFailed) return;

    const panel = document.getElementById("reviewDetails");
    const list = document.getElementById("reviewDetailsLines");
    const title = document.getElementById("reviewDetailsTitle");
    const intro = document.getElementById("reviewDetailsMessage");
    panel.dataset.kind = downloadFailed || outcome === "failed" ? "error" : "warning";
    if (downloadFailed) {
        title.textContent = unavailable ? "Resultatfilen är inte längre tillgänglig" : "Resultatfilen kunde inte hämtas";
        intro.textContent = unavailable ? resultUnavailableMessage :
            "Den här nedladdningen misslyckades. Stäng rutan och försök ladda ner samma resultat igen.";
    } else if (outcome === "failed") {
        title.textContent = "Granskningen misslyckades";
        intro.textContent = typeof message === "string" && message ? message : "Ingen resultatfil kunde levereras.";
    } else {
        title.textContent = "Delvis genomförd granskning";
        intro.textContent = "Delresultatet har laddats ner. Alla delar kunde inte granskas.";
    }
    list.replaceChildren();
    function line(text) {
        const item = document.createElement("li");
        item.textContent = text;
        list.append(item);
    }
    const names = {local: "Lokal granskning", global: "Global granskning", job: "Bearbetning"};
    const states = {
        complete: "Fullständigt genomförd", partial: "Delvis genomförd",
        failed: "Misslyckad", skipped: "Hoppades över", no_text: "Ingen granskningsbar text",
        unknown: "Täckningsuppgifter saknas", not_requested: "Inte vald"
    };
    if (!details || details.outcome !== outcome) {
        line(outcome === "failed" ? "Detaljerad granskningsinformation saknas."
            : "Detaljerad granskningsinformation saknas. Kontrollera resultatfilen om en sådan levererades.");
    } else {
        for (const phase of ["local", "global"]) {
            const row = details[phase];
            let message = (Object.hasOwn(states, row?.state) ? states[row.state] : states.unknown) + ".";
            const counts = row?.coverage;
            if (counts && ["completed", "planned", "failed", "skipped", "pending"].every(
                key => Number.isSafeInteger(counts[key]) && counts[key] >= 0) && counts.planned > 0) {
                message += ` ${counts.completed} av ${counts.planned} delar granskade. ${counts.failed} misslyckades, ${counts.skipped} hoppades över.`;
                if (counts.pending) message += ` ${counts.pending} delar saknar slutstatus.`;
            }
            line(`${names[phase]}: ${message}`);
        }
        if (Array.isArray(details.reasons)) {
            for (const reason of details.reasons) {
                if (Object.hasOwn(names, reason?.phase) && typeof reason.message === "string") {
                    line(`Felorsak – ${names[reason.phase]}: ${reason.message}`);
                }
            }
        }
        if (details.stopped_by) line("Nya anrop stoppades efter ett permanent API-fel. Redan påbörjade anrop fick avslutas.");
    }
    if (!panel.open) panel.showModal();
}

let processingTimer = null;

function startProcessing() {
    stopProcessing();
    const overlay = document.getElementById("spinner-container");
    const form = document.getElementById("uploadForm");
    const started = performance.now();
    const elapsed = document.getElementById("processingElapsed");
    document.getElementById("status").textContent = "";
    const reviewDialog = document.getElementById("reviewDetails");
    if (reviewDialog.open) reviewDialog.close();
    document.getElementById("reviewDetailsLines").replaceChildren();
    document.getElementById("processingDetail").textContent = "Dokumentet skickas och API-nyckeln och modellen kontrolleras…";
    document.getElementById("processingLevel").textContent =
        `Bearbetningsnivå: ${document.getElementById("editLevelDisplay").textContent}`;
    function tick() {
        const seconds = Math.floor((performance.now() - started) / 1000);
        elapsed.textContent = `${String(Math.floor(seconds / 60)).padStart(2, "0")}:${String(seconds % 60).padStart(2, "0")}`;
    }
    tick();
    form.setAttribute("aria-busy", "true");
    overlay.hidden = false;
    processingTimer = setInterval(tick, 1000);
}

function stopProcessing() {
    if (processingTimer !== null) clearInterval(processingTimer);
    processingTimer = null;
    document.getElementById("spinner-container").hidden = true;
    document.getElementById("uploadForm").removeAttribute("aria-busy");
}

function updateStatus(message, className) {
    if (className === "status-info" && !document.getElementById("spinner-container").hidden) {
        const detail = document.getElementById("processingDetail");
        if (detail.textContent !== message) detail.textContent = message;
        return;
    }
    const status = document.getElementById("status");
    status.className = className;
    status.textContent = message;
}

// En startad eller osäker körning behåller spärren. Endast en bekräftad
// avvisning före jobbstart får återställa formulärets tidigare tillstånd.
function lockUI() {
    const ids = ["documentFile", "apiKey", "model", "editablePrompt", "editLevel", "temperature", "includeMotivations", "globalReview", "includeAboutSection", "computeLix", "simpleMarking", "trackedChanges", "button"];
    const controls = ids.map(id => document.getElementById(id)).filter(Boolean);
    const previous = controls.map(el => [el, el.disabled]);
    controls.forEach(el => { el.disabled = true; });
    return () => previous.forEach(([el, disabled]) => { el.disabled = disabled; });
}


document.getElementById("uploadForm").addEventListener("submit_old", async (e) => {
    e.preventDefault();

    const fileInput = document.getElementById("documentFile");
    const file = fileInput.files[0];
    const apiKey = document.getElementById("apiKey").value.trim();
    const model = document.getElementById("model").value;
    const editablePrompt = document.getElementById("editablePrompt").value.trim();
    const temperature = parseFloat(document.getElementById("temperature").value);
    const includeMotivations = document.getElementById("includeMotivations").checked;
    const docxMode = document.querySelector('input[name="docxMode"]:checked').value;

    // Lock all elements on page
    document.getElementById("documentFile").disabled = true;
    document.getElementById("apiKey").disabled = true;
    document.getElementById("model").disabled = true;
    document.getElementById("editablePrompt").disabled = true;
    document.getElementById("temperature").disabled = true;
    document.getElementById("includeMotivations").disabled = true;
    document.getElementById("simpleMarking").disabled = true;
    document.getElementById("trackedChanges").disabled = true;
    document.getElementById("button").disabled = true;


    const status = document.getElementById("status");

    if (!file || !apiKey) {
        status.className = "status-error";
        status.textContent = "❌ Du måste välja en fil och ange din API-nyckel.";
        return;
    }

    lockUI();
    startProcessing();

    const formData = new FormData();
    formData.append("file", file);
    formData.append("api_key", apiKey);
    formData.append("model", model);
    formData.append("editable_prompt", editablePrompt);
    if (editLevelConfig) formData.append("edit_level", document.getElementById("editLevel").value);
    formData.append("temperature", temperature);
    formData.append("include_motivations", includeMotivations);
    formData.append("docx_mode", docxMode);

    // Save the API key for future visits
    localStorage.setItem("openai_api_key", apiKey);

    try {
        const response = await fetch("/upload/", {
        method: "POST",
        body: formData
        });

        if (!response.ok) throw new Error("Upload failed");

        const blob = await response.blob();
        const downloadUrl = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = downloadUrl;
        a.download = file.name.replace(/\.[^.]+$/, "_klarspråkad" + file.name.slice(file.name.lastIndexOf(".")));
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(downloadUrl);

        status.className = "status-success";
        status.textContent = "✅ Färdig! Filen laddades ner.";
    } catch (err) {
        console.error("Upload error:", err);
        status.className = "status-error";
        status.textContent = "❌ Tekniskt fel vid överföring.";
    } finally {
        stopProcessing();
    }
});
    