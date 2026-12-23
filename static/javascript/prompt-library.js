/* Explicit, browser-local personal instructions. No API key, document,
 * runtime data, or server-owned locked instructions are stored here. */
const PROMPT_LIBRARY_KEY = "klarsprakshjalpen.saved-prompts.v1";
const PROMPT_LIBRARY_FORMAT = "klarsprakshjalpen.saved-prompts";
const PROMPT_LIBRARY_SCHEMA = 1;
const PROMPT_LIBRARY_MAX_RECORDS = 20;
const PROMPT_LIBRARY_MAX_NAME = 60;
const PROMPT_LIBRARY_MAX_BYTES = 1024 * 1024;
const PROMPT_LIBRARY_ID = /^p_[0-9a-f]{32}$/;

class PromptLibraryError extends Error {}

function libraryFields(value, fields) {
    return value && typeof value === "object" && !Array.isArray(value)
        && Object.keys(value).length === fields.length && fields.every(field => Object.hasOwn(value, field));
}

function normalizePromptName(value) {
    return value.normalize("NFC").trim();
}

function promptNameKey(value) {
    return normalizePromptName(value).toLocaleLowerCase("sv-SE");
}

function validatePromptName(value, catalog) {
    if (typeof value !== "string" || !normalizePromptName(value)
            || countPromptCharacters(value) > PROMPT_LIBRARY_MAX_NAME
            || /[\p{Cc}\p{Cs}]/u.test(value) || PROMPT_MARKER_PATTERN.test(value)) {
        throw new PromptLibraryError("Ange ett giltigt namn med högst 60 tecken.");
    }
    const name = normalizePromptName(value);
    if (catalog.variants.some(variant => promptNameKey(variant.label) === promptNameKey(name))) {
        throw new PromptLibraryError("Välj ett annat namn än standardvarianternas namn.");
    }
    return name;
}

function promptLibraryEnvelope(records) {
    return {format: PROMPT_LIBRARY_FORMAT, schema_version: PROMPT_LIBRARY_SCHEMA, instructions: records};
}

// Validate every record before a caller is allowed to write anything.
// Only the exact portable fields are allowed; no extra private/job data.
function validatePromptLibraryEnvelope(value, catalog) {
    if (!libraryFields(value, ["format", "schema_version", "instructions"])
            || value.format !== PROMPT_LIBRARY_FORMAT || value.schema_version !== PROMPT_LIBRARY_SCHEMA
            || !Array.isArray(value.instructions) || value.instructions.length > PROMPT_LIBRARY_MAX_RECORDS) {
        throw new PromptLibraryError("Filen eller biblioteket har fel format, version eller antal instruktioner.");
    }
    const ids = new Set(), names = new Set();
    return Object.freeze(value.instructions.map(record => {
        if (!libraryFields(record, ["id", "name", "base_id", "base_version", "text"])
                || typeof record.id !== "string" || !PROMPT_LIBRARY_ID.test(record.id)
                || typeof record.base_id !== "string" || !catalog.variants.some(v => v.id === record.base_id)
                || typeof record.base_version !== "string" || !PROMPT_VERSION_PATTERN.test(record.base_version)
                || validateEditorialPrompt(record.text, catalog.max_prompt_chars)
                || record.text !== normalizeEditorialPrompt(record.text)) {
            throw new PromptLibraryError("En sparad instruktion har ogiltigt innehåll eller okänd standardvariant.");
        }
        const name = validatePromptName(record.name, catalog);
        if (name !== record.name || ids.has(record.id) || names.has(promptNameKey(name))) {
            throw new PromptLibraryError("Biblioteket innehåller ogiltiga eller dubblerade namn eller id:n.");
        }
        ids.add(record.id);
        names.add(promptNameKey(name));
        return Object.freeze({id: record.id, name, base_id: record.base_id,
            base_version: record.base_version, text: record.text});
    }));
}

function decodePromptLibrary(raw, catalog) {
    if (typeof raw !== "string" || raw.length > PROMPT_LIBRARY_MAX_BYTES
            || new TextEncoder().encode(raw).byteLength > PROMPT_LIBRARY_MAX_BYTES) {
        throw new PromptLibraryError("Filen är för stor (högst 1 MiB).");
    }
    let data;
    try {
        data = JSON.parse(raw);
    } catch {
        throw new PromptLibraryError("Filen innehåller inte giltig JSON.");
    }
    return validatePromptLibraryEnvelope(data, catalog);
}

function encodePromptLibrary(records, catalog) {
    const validated = validatePromptLibraryEnvelope(promptLibraryEnvelope(records), catalog);
    const raw = JSON.stringify(promptLibraryEnvelope(validated), null, 2);
    if (new TextEncoder().encode(raw).byteLength > PROMPT_LIBRARY_MAX_BYTES) {
        throw new PromptLibraryError("Biblioteket är för stort (högst 1 MiB).");
    }
    return raw;
}

function mergePromptLibraries(current, imported, catalog) {
    if (!imported.length) throw new PromptLibraryError("Filen innehåller inga instruktioner.");
    if (current.length + imported.length > PROMPT_LIBRARY_MAX_RECORDS) {
        throw new PromptLibraryError("Importen ryms inte. Högst 20 instruktioner kan sparas.");
    }
    const ids = new Set(current.map(record => record.id));
    const names = new Set(current.map(record => promptNameKey(record.name)));
    if (imported.some(record => ids.has(record.id) || names.has(promptNameKey(record.name)))) {
        throw new PromptLibraryError("Importen innehåller namn eller id:n som redan finns. Inget importerades.");
    }
    const merged = [...current, ...imported];
    encodePromptLibrary(merged, catalog); // Check the combined serialized size too.
    return merged;
}

function newPromptLibraryId(records) {
    for (let attempt = 0; attempt < 5; attempt++) {
        const bytes = crypto.getRandomValues(new Uint8Array(16));
        const id = "p_" + Array.from(bytes, byte => byte.toString(16).padStart(2, "0")).join("");
        if (!records.some(record => record.id === id)) return id;
    }
    throw new PromptLibraryError("Kunde inte skapa en ny instruktion. Försök igen.");
}

class PromptLibraryStore {
    constructor(catalog) {
        this.catalog = catalog;
        this.raw = null;
        this.records = Object.freeze([]);
        this.available = false;
    }

    load() {
        try {
            const raw = localStorage.getItem(PROMPT_LIBRARY_KEY);
            this.records = raw === null ? Object.freeze([]) : decodePromptLibrary(raw, this.catalog);
            this.raw = raw;
            this.available = true;
        } catch {
            // Do not repair or overwrite corrupt/unavailable storage.
            this.available = false;
        }
    }

    assertUnchanged() {
        if (!this.available) throw new PromptLibraryError("Personlig lagring är inte tillgänglig.");
        let current;
        try {
            current = localStorage.getItem(PROMPT_LIBRARY_KEY);
        } catch {
            throw new PromptLibraryError("Kunde inte läsa personlig lagring. Inga instruktioner har ändrats.");
        }
        if (current !== this.raw) {
            throw new PromptLibraryError("Biblioteket har ändrats i en annan flik. Stäng och öppna editorn igen.");
        }
    }

    write(records) {
        const raw = encodePromptLibrary(records, this.catalog);
        const validated = decodePromptLibrary(raw, this.catalog);
        this.assertUnchanged();
        try {
            localStorage.setItem(PROMPT_LIBRARY_KEY, raw);
        } catch {
            throw new PromptLibraryError("Kunde inte spara instruktionerna. Kontrollera webbläsarens lagring. Inga ändringar sparades.");
        }
        // Update the in-memory snapshot only after the storage write succeeds.
        this.raw = raw;
        this.records = validated;
    }
}

class PromptLibraryController {
    constructor(editor) {
        this.parent = editor;
        this.store = null;
        this.session = 0;
        this.readToken = 0;
        this.pending = null;
        this.panel = document.getElementById("promptLibraryPanel");
        this.select = document.getElementById("promptSavedSelect");
        this.name = document.getElementById("promptSavedName");
        this.nameEntry = document.getElementById("promptLibraryNameEntry");
        this.newName = document.getElementById("promptNewName");
        this.nameError = document.getElementById("promptLibraryNameError");
        this.loadButton = document.getElementById("promptSavedLoad");
        this.deleteButton = document.getElementById("promptSavedDelete");
        this.saveButton = document.getElementById("promptSavedSave");
        this.updateButton = document.getElementById("promptSavedUpdate");
        this.importButton = document.getElementById("promptSavedImport");
        this.exportButton = document.getElementById("promptSavedExport");
        this.file = document.getElementById("promptSavedFile");
        this.count = document.getElementById("promptLibraryCount");
        this.status = document.getElementById("promptLibraryStatus");
        this.confirmDialog = document.getElementById("promptLibraryConfirmDialog");
        this.confirmTitle = document.getElementById("promptLibraryConfirmTitle");
        this.confirmMessage = document.getElementById("promptLibraryConfirmMessage");
        this.confirmButton = document.getElementById("promptLibraryConfirmApply");
        this.confirmCancel = document.getElementById("promptLibraryConfirmCancel");
        this.select.addEventListener("change", () => this.updateControls());
        this.newName.addEventListener("input", () => {this.nameError.textContent = "";});
        this.newName.addEventListener("keydown", event => {
            if (event.key === "Enter" && !event.isComposing && this.pending?.nameEntry) {
                event.preventDefault();
                this.confirmAction();
            }
        });
        this.loadButton.addEventListener("click", () => this.loadSelected());
        this.deleteButton.addEventListener("click", () => this.deleteSelected());
        this.saveButton.addEventListener("click", () => this.saveNew());
        this.updateButton.addEventListener("click", () => this.updateSelected());
        this.exportButton.addEventListener("click", () => this.exportAll());
        this.importButton.addEventListener("click", () => {
            if (!this.canInteract()) return;
            this.readToken++;
            this.file.value = "";
            this.file.click();
        });
        this.file.addEventListener("change", () => this.importFile());
        this.confirmCancel.addEventListener("click", () => this.dismissConfirmation());
        this.confirmButton.addEventListener("click", () => this.confirmAction());
        bindPromptDialogDismiss(this.confirmDialog, () => this.dismissConfirmation());
        this.confirmDialog.addEventListener("close", () => {
            if (!this.confirmDialog.open) {
                this.pending = null;
                this.nameEntry.hidden = true;
                this.newName.value = "";
                this.nameError.textContent = "";
                this.updateControls();
            }
        });
        this.updateControls();
    }

    open() {
        this.session++;
        this.readToken++;
        this.store = new PromptLibraryStore(this.parent.catalog);
        this.store.load();
        const linked = this.store.records.find(record => record.id === this.parent.draftSavedId
            && record.base_id === this.parent.draftVariant.id
            && record.base_version === this.parent.draftOriginVersion);
        this.parent.draftSavedId = linked?.id ?? null;
        this.renderRecords(linked?.id ?? "");
        this.showDraftName();
        if (!this.store.available) {
            this.message("Personliga instruktioner kunde inte läsas. Befintliga data har inte ändrats. Redigering utan sparning fungerar.", true);
        } else {
            this.message("");
        }
        this.updateControls();
    }

    close() {
        this.session++;
        this.readToken++;
        this.dismissConfirmation(false);
        this.store = null;
        this.panel.open = false;
        this.file.value = "";
        this.name.textContent = "Ej sparad";
        this.renderRecords("");
        this.message("");
        this.updateControls();
    }

    message(text, error = false) {
        this.status.textContent = text;
        this.status.dataset.kind = error ? "error" : "info";
    }

    reportError(error) {
        this.message(error instanceof PromptLibraryError ? error.message
            : "Kunde inte slutföra åtgärden. Inga instruktioner har ändrats.", true);
    }

    canInteract() {
        return !!this.store?.available && this.parent.editor.open && !this.parent.locked
            && !this.confirmDialog.open;
    }

    selected() {
        return this.store?.records.find(record => record.id === this.select.value);
    }

    linked() {
        return this.store?.records.find(record => record.id === this.parent.draftSavedId);
    }

    showDraftName() {
        this.name.textContent = this.linked()?.name ?? "Ej sparad";
    }

    // Save is enabled for modified text, including an applied but unsaved
    // customization reopened in the editor. It is not a copy-standard action.
    textDiffers() {
        const linked = this.linked();
        return !!this.parent.draftVariant && normalizeEditorialPrompt(this.parent.text.value)
            !== (linked?.text ?? this.parent.draftVariant.editable_prompt);
    }

    validDraft() {
        return this.canInteract() && !validateEditorialPrompt(this.parent.text.value, this.parent.catalog.max_prompt_chars);
    }

    renderRecords(selectedId) {
        const records = this.store?.records ?? [];
        const placeholder = document.createElement("option");
        placeholder.value = "";
        placeholder.textContent = "Välj sparad instruktion";
        this.select.replaceChildren(placeholder, ...records.map(record => {
            const option = document.createElement("option");
            option.value = record.id;
            option.textContent = record.name;
            return option;
        }));
        this.select.value = records.some(record => record.id === selectedId) ? selectedId : "";
        this.count.textContent = this.store?.available ? `(${records.length}/${PROMPT_LIBRARY_MAX_RECORDS})` : "";
        this.updateControls();
    }

    updateControls() {
        const active = this.canInteract();
        const selected = this.selected();
        const validDraft = this.validDraft();
        const changed = validDraft && this.textDiffers();
        this.select.disabled = !active;
        this.loadButton.disabled = this.deleteButton.disabled = !active || !selected;
        this.saveButton.disabled = !changed || this.store.records.length >= PROMPT_LIBRARY_MAX_RECORDS;
        // Update the loaded/saved draft, not a different highlighted entry.
        this.updateButton.disabled = !changed || !this.linked();
        this.importButton.disabled = !active || this.store.records.length >= PROMPT_LIBRARY_MAX_RECORDS;
        this.exportButton.disabled = !active || !this.store.records.length;
        this.file.disabled = this.importButton.disabled;
    }

    ask(title, text, label, action, focusTarget, nameEntry = false) {
        if (!this.canInteract()) return;
        this.readToken++; // An in-flight import cannot interrupt a new modal.
        this.pending = {action, focusTarget, session: this.session, nameEntry};
        this.nameEntry.hidden = !nameEntry;
        this.newName.value = "";
        this.nameError.textContent = "";
        this.confirmTitle.textContent = title;
        this.confirmMessage.textContent = text;
        this.confirmButton.textContent = label;
        this.confirmDialog.showModal();
        (nameEntry ? this.newName : this.confirmCancel).focus();
        this.updateControls();
    }

    dismissConfirmation(restoreFocus = true) {
        const target = this.pending?.focusTarget;
        this.pending = null;
        if (this.confirmDialog.open) this.confirmDialog.close();
        this.nameEntry.hidden = true;
        this.newName.value = "";
        this.nameError.textContent = "";
        this.updateControls();
        if (restoreFocus && target && this.parent.editor.open && !this.parent.locked) {
            (target.disabled ? this.parent.text : target).focus();
        }
    }

    confirmAction() {
        const pending = this.pending;
        if (!pending || !this.confirmDialog.open || pending.session !== this.session
                || !this.parent.editor.open || this.parent.locked) return;
        if (pending.nameEntry) {
            // Keep the popup open when validation or storage fails, so the
            // user can correct the name or cancel without losing the draft.
            try {
                pending.action(this.newName.value);
                this.dismissConfirmation();
            } catch (error) {
                this.nameError.textContent = error instanceof PromptLibraryError ? error.message
                    : "Kunde inte spara instruktionen. Inga ändringar sparades.";
                this.newName.focus();
            }
            return;
        }
        this.dismissConfirmation();
        try {
            pending.action();
        } catch (error) {
            this.reportError(error);
        }
    }

    draftRecord(id, name) {
        const text = this.parent.text.value;
        const problem = validateEditorialPrompt(text, this.parent.catalog.max_prompt_chars);
        if (problem) throw new PromptLibraryError(problem);
        return {id, name: validatePromptName(name, this.parent.catalog),
            base_id: this.parent.draftVariant.id, base_version: this.parent.draftOriginVersion,
            text: normalizeEditorialPrompt(text)};
    }

    assertUniqueName(record) {
        if (this.store.records.some(item => item.id !== record.id
                && promptNameKey(item.name) === promptNameKey(record.name))) {
            throw new PromptLibraryError("Namnet används redan. Välj ett unikt namn.");
        }
    }

    saved(record, message) {
        this.parent.draftSavedId = record.id;
        this.parent.rememberDraftBaseline();
        this.showDraftName();
        this.renderRecords(record.id);
        this.message(message);
    }

    saveNew() {
        if (!this.validDraft() || !this.textDiffers() || this.store.records.length >= PROMPT_LIBRARY_MAX_RECORDS) return;
        this.ask("Spara instruktion", "Ge den nya personliga instruktionen ett namn.", "Spara", name => {
            if (!this.textDiffers() || this.store.records.length >= PROMPT_LIBRARY_MAX_RECORDS) {
                throw new PromptLibraryError("Instruktionen kan inte sparas.");
            }
            const record = this.draftRecord(newPromptLibraryId(this.store.records), name);
            this.assertUniqueName(record);
            this.store.write([...this.store.records, record]);
            this.saved(record, "Instruktionen sparades. Klicka på Klar för att tillämpa utkastet.");
        }, this.saveButton, true);
    }

    updateSelected() {
        if (!this.validDraft() || !this.textDiffers()) return;
        const linked = this.linked();
        if (!linked) return;
        try {
            const record = this.draftRecord(linked.id, linked.name);
            this.ask("Uppdatera sparad instruktion?", `Ersätta den sparade instruktionen ”${linked.name}” med utkastet?`,
                "Uppdatera", () => {
                    this.store.write(this.store.records.map(item => item.id === record.id ? record : item));
                    this.saved(record, "Den sparade instruktionen uppdaterades. Klicka på Klar för att tillämpa utkastet.");
                    this.parent.text.focus();
                }, this.updateButton);
        } catch (error) {
            this.reportError(error);
        }
    }

    deleteSelected() {
        if (!this.canInteract()) return;
        const selected = this.selected();
        if (!selected) return;
        this.ask("Ta bort sparad instruktion?", `Ta bort ”${selected.name}” från den här webbläsaren? Det aktuella utkastet ändras inte.`,
            "Ta bort", () => {
                this.store.write(this.store.records.filter(record => record.id !== selected.id));
                if (this.parent.draftSavedId === selected.id) {
                    this.parent.draftSavedId = null;
                    this.name.textContent = "Ej sparad";
                }
                this.renderRecords("");
                this.message("Den sparade instruktionen togs bort. Utkastet är oförändrat.");
                this.select.focus();
            }, this.deleteButton);
    }

    loadSelected() {
        if (!this.canInteract()) return;
        const selected = this.selected();
        if (!selected) return;
        const load = () => {
            this.store.assertUnchanged();
            this.parent.loadSavedDraft(selected);
            this.showDraftName();
            this.renderRecords(selected.id);
            this.message("Instruktionen lästes in i utkastet. Klicka på Klar för att använda den.");
            this.parent.text.focus();
        };
        if (this.parent.draftChanged()) {
            this.ask("Ersätta utkastet?", "Du har ändrat utkastet. Läs in den sparade instruktionen och kasta de ändringar som inte har sparats?",
                "Läs in", load, this.loadButton);
        } else {
            try { load(); } catch (error) { this.reportError(error); }
        }
    }

    resetLink() {
        this.parent.draftSavedId = null;
        this.name.textContent = "Ej sparad";
        this.renderRecords("");
        this.message("");
    }

    async importFile() {
        const token = ++this.readToken, session = this.session;
        const file = this.file.files?.[0];
        this.file.value = "";
        if (!file || !this.canInteract()) return;
        const stillCurrent = () => token === this.readToken && session === this.session && this.canInteract();
        try {
            if (!Number.isSafeInteger(file.size) || file.size < 1 || file.size > PROMPT_LIBRARY_MAX_BYTES) {
                throw new PromptLibraryError("Välj en JSON-fil på högst 1 MiB.");
            }
            const bytes = await file.arrayBuffer();
            if (!stillCurrent()) return;
            if (bytes.byteLength > PROMPT_LIBRARY_MAX_BYTES) throw new PromptLibraryError("Filen är för stor (högst 1 MiB).");
            let raw;
            try {
                raw = new TextDecoder("utf-8", {fatal: true}).decode(bytes);
            } catch {
                throw new PromptLibraryError("Filen är inte giltig UTF-8.");
            }
            const imported = decodePromptLibrary(raw, this.parent.catalog);
            this.store.assertUnchanged();
            mergePromptLibraries(this.store.records, imported, this.parent.catalog);
            this.ask("Importera instruktioner?", `Importera ${imported.length} instruktioner i det personliga biblioteket? De sparas okrypterat i denna webbläsarprofil. Ingen instruktion tillämpas automatiskt.`,
                "Importera", () => {
                    const merged = mergePromptLibraries(this.store.records, imported, this.parent.catalog);
                    this.store.write(merged);
                    this.renderRecords(this.select.value);
                    this.message(`${imported.length} instruktioner importerades. Välj och läs in den instruktion du vill använda.`);
                }, this.importButton);
        } catch (error) {
            if (stillCurrent()) this.reportError(error);
        }
    }

    exportAll() {
        if (!this.canInteract() || !this.store.records.length) return;
        let url = null, link = null;
        try {
            this.store.assertUnchanged();
            const raw = encodePromptLibrary(this.store.records, this.parent.catalog);
            url = URL.createObjectURL(new Blob([raw], {type: "application/json;charset=utf-8"}));
            link = document.createElement("a");
            link.href = url;
            link.download = "Klarsprakshjalpen-promptinstruktioner.json";
            document.body.appendChild(link);
            link.click();
            this.message("Exportfilen innehåller dina personliga instruktioner i klartext.");
        } catch (error) {
            this.reportError(error);
        } finally {
            if (link) link.remove();
            if (url) setTimeout(() => URL.revokeObjectURL(url), 0);
        }
    }
}
