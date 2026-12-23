/* Local editorial instructions only. The server owns the catalog and all
 * locked rules. Applied state and the temporary modal draft live solely
 * in this page; explicit named storage is delegated to the library controller. */

const PROMPT_ID_PATTERN = /^[a-z][a-z0-9_]{0,63}$/;
const PROMPT_VERSION_PATTERN = /^[1-9][0-9]{0,3}\.[0-9]{1,3}$/;
const PROMPT_MARKER_PATTERN = /<!--\s*(?:START|END)_(?:LOCKED|EDITABLE)\s*-->/i;

function normalizeEditorialPrompt(text) {
    return text.replace(/\r\n?/g, "\n").trim();
}

function countPromptCharacters(text) {
    return [...text].length; // Server counts Unicode code points, not UTF-16 units.
}

function validateEditorialPrompt(text, maxChars) {
    if (typeof text !== "string" || !normalizeEditorialPrompt(text)) {
        return "Instruktionen får inte vara tom.";
    }
    if (countPromptCharacters(text) > maxChars) {
        return `Instruktionen får innehålla högst ${maxChars.toLocaleString("sv-SE")} tecken.`;
    }
    // Same marker and control-character restrictions as the server.
    if (PROMPT_MARKER_PATTERN.test(text) || /[\p{Cc}\p{Cs}]/u.test(text.replace(/[\n\r\t]/g, ""))) {
        return "Instruktionen innehåller otillåtna markörer eller tecken.";
    }
    return "";
}

function validatePromptCatalog(data) {
    function hasFields(value, fields) {
        return value && typeof value === "object" && !Array.isArray(value)
            && Object.keys(value).length === fields.length
            && fields.every(field => Object.hasOwn(value, field));
    }
    function validVersion(value) {
        return typeof value === "string" && PROMPT_VERSION_PATTERN.test(value);
    }
    function validMetadata(value, maxLength) {
        return typeof value === "string" && value === value.trim() && countPromptCharacters(value) > 0
            && countPromptCharacters(value) <= maxLength
            && !/[\p{Cc}\p{Cs}]/u.test(value) && !PROMPT_MARKER_PATTERN.test(value);
    }
    if (!hasFields(data, ["schema_version", "policy_version", "default_id", "max_prompt_chars", "variants"])
            || data.schema_version !== 1 || data.default_id !== "iaf_standard"
            || !validVersion(data.policy_version)
            || !Number.isSafeInteger(data.max_prompt_chars) || data.max_prompt_chars < 1
            || data.max_prompt_chars > 24000 || !Array.isArray(data.variants)
            || data.variants.length < 1 || data.variants.length > 20) {
        throw new Error("Invalid prompt catalog");
    }
    const ids = new Set(), labels = new Set();
    const variants = data.variants.map(item => {
        if (!hasFields(item, ["id", "label", "description", "version", "editable_prompt"])
                || typeof item.id !== "string" || !PROMPT_ID_PATTERN.test(item.id)
                || ids.has(item.id) || !validMetadata(item.label, 100) || labels.has(item.label)
                || !validMetadata(item.description, 300) || !validVersion(item.version)
                || validateEditorialPrompt(item.editable_prompt, data.max_prompt_chars)) {
            throw new Error("Invalid prompt variant");
        }
        ids.add(item.id);
        labels.add(item.label);
        return Object.freeze({
            id: item.id, label: item.label, description: item.description,
            version: item.version, editable_prompt: normalizeEditorialPrompt(item.editable_prompt)
        });
    });
    if (!ids.has(data.default_id)) throw new Error("Missing default prompt");
    return Object.freeze({
        default_id: data.default_id, policy_version: data.policy_version,
        max_prompt_chars: data.max_prompt_chars, variants: Object.freeze(variants)
    });
}

// Escape/native cancel, explicit cancel and genuine backdrop clicks all
// discard a draft. Clicking dialog padding or dragging text outside does not.
function bindPromptDialogDismiss(dialog, dismiss) {
    let backdropPressed = false;
    function outside(event) {
        const rect = dialog.getBoundingClientRect();
        return event.target === dialog && (event.clientX < rect.left || event.clientX >= rect.right
            || event.clientY < rect.top || event.clientY >= rect.bottom);
    }
    dialog.addEventListener("cancel", event => {
        event.preventDefault();
        dismiss();
    });
    dialog.addEventListener("pointerdown", event => { backdropPressed = outside(event); });
    dialog.addEventListener("pointercancel", () => { backdropPressed = false; });
    dialog.addEventListener("click", event => {
        if (backdropPressed && outside(event)) dismiss();
        backdropPressed = false;
    });
}

class LocalPromptEditor {
    constructor(onAvailabilityChange) {
        this.onAvailabilityChange = onAvailabilityChange;
        this.catalog = null;
        this.applied = null;
        this.draftVariant = null;
        this.draftOriginVersion = null;
        this.draftSavedId = null;
        this.draftBaseline = null;
        this.pendingVariant = null;
        this.locked = false;
        this.select = document.getElementById("promptVariant");
        this.description = document.getElementById("promptVariantDescription");
        this.state = document.getElementById("promptVariantState");
        this.editButton = document.getElementById("editPromptButton");
        this.editor = document.getElementById("promptEditorDialog");
        this.base = document.getElementById("promptEditorBase");
        this.text = document.getElementById("promptEditorText");
        this.count = document.getElementById("promptEditorCount");
        this.error = document.getElementById("promptEditorError");
        this.applyButton = document.getElementById("promptEditorApply");
        this.resetButton = document.getElementById("promptEditorReset");
        this.switchDialog = document.getElementById("promptSwitchDialog");
        this.switchMessage = document.getElementById("promptSwitchMessage");
        this.switchCancel = document.getElementById("promptSwitchCancel");
        this.select.addEventListener("change", () => this.selectVariant());
        this.editButton.addEventListener("click", () => this.openEditor());
        this.text.addEventListener("input", () => this.refreshDraft());
        this.resetButton.addEventListener("click", () => this.resetDraft());
        this.applyButton.addEventListener("click", () => this.applyDraft());
        document.getElementById("promptEditorCancel").addEventListener("click", () => this.dismissEditor());
        this.switchCancel.addEventListener("click", () => this.dismissSwitch());
        document.getElementById("promptSwitchConfirm").addEventListener("click", () => this.confirmSwitch());
        bindPromptDialogDismiss(this.editor, () => this.dismissEditor());
        bindPromptDialogDismiss(this.switchDialog, () => this.dismissSwitch());
        this.editor.addEventListener("close", () => {
            if (!this.editor.open) {
                this.clearDraft();
                if (!this.locked && !this.switchDialog.open) this.editButton.focus();
                this.syncControls();
            }
        });
        this.switchDialog.addEventListener("close", () => {
            if (!this.switchDialog.open) {
                this.pendingVariant = null;
                if (!this.locked && !this.editor.open) this.select.focus();
                this.syncControls();
            }
        });
        this.library = new PromptLibraryController(this);
        this.syncControls();
    }

    async load() {
        try {
            if (typeof this.editor.showModal !== "function" || typeof this.switchDialog.showModal !== "function"
                    || typeof this.library.confirmDialog.showModal !== "function") {
                throw new Error("Modal dialogs unavailable");
            }
            const response = await fetch("/review_prompts", {cache: "no-store"});
            if (!response.ok) throw new Error("Prompt catalog unavailable");
            const catalog = validatePromptCatalog(await response.json());
            this.catalog = catalog;
            this.select.replaceChildren(...catalog.variants.map(variant => {
                const option = document.createElement("option");
                option.value = variant.id;
                option.textContent = variant.label;
                return option;
            }));
            this.useStandard(catalog.variants.find(variant => variant.id === catalog.default_id));
        } catch {
            this.catalog = null;
            this.applied = null;
            const option = document.createElement("option");
            option.value = "";
            option.textContent = "Promptinstruktioner saknas";
            this.select.replaceChildren(option);
            this.description.textContent = "";
            this.state.dataset.kind = "error";
            this.state.textContent = "Promptinstruktionerna kunde inte laddas. Ladda om sidan.";
            this.syncControls();
        }
    }

    ready() {
        return !!this.catalog && !!this.applied;
    }

    canSubmit() {
        return this.ready() && !this.locked && !this.editor.open && !this.switchDialog.open
            && this.select.value === this.applied.variant.id;
    }

    syncControls() {
        const disabled = !this.ready() || this.locked || this.editor.open || this.switchDialog.open;
        this.select.disabled = disabled;
        this.editButton.disabled = disabled;
        this.onAvailabilityChange();
    }

    renderApplied() {
        this.select.value = this.applied.variant.id;
        this.description.textContent = this.applied.variant.description;
        const {customized, savedName, savedTextDiffers} = this.applied;
        this.state.dataset.kind = customized || savedName ? "custom" : "standard";
        // Display the applied snapshot, never the highlighted library entry
        // or a subsequent edit of the draft. Names remain browser-local.
        this.state.textContent = savedName
            ? `Anpassad: ${savedName}${savedTextDiffers ? " (ändrad)" : ""}`
            : customized ? "Anpassad instruktion" : "Standardtext";
        this.syncControls();
    }

    useStandard(variant) {
        this.applied = Object.freeze({variant, text: variant.editable_prompt, customized: false});
        this.renderApplied();
    }

    selectVariant() {
        if (!this.ready()) return;
        const id = this.select.value;
        // A switch never changes applied state unless it is accepted.
        this.select.value = this.applied.variant.id;
        if (this.locked || this.editor.open || this.switchDialog.open) return;
        const variant = this.catalog.variants.find(item => item.id === id);
        if (!variant || id === this.applied.variant.id) return;
        if (!this.applied.customized) {
            this.useStandard(variant);
            return;
        }
        this.pendingVariant = variant;
        this.switchMessage.textContent = `Du har anpassat instruktionen för ${this.applied.variant.label}. Om du byter till ${variant.label} försvinner anpassningen för den här sidan.`;
        this.switchDialog.showModal();
        this.switchCancel.focus();
        this.syncControls();
    }

    dismissSwitch() {
        if (!this.switchDialog.open) return;
        this.pendingVariant = null;
        this.switchDialog.close();
        this.syncControls();
        if (!this.locked) this.select.focus();
    }

    confirmSwitch() {
        if (this.locked || !this.switchDialog.open || !this.pendingVariant) return;
        const variant = this.pendingVariant;
        this.dismissSwitch();
        this.useStandard(variant);
    }

    openEditor() {
        if (!this.canSubmit()) return;
        this.draftVariant = this.applied.variant;
        this.draftOriginVersion = this.applied.originVersion ?? this.draftVariant.version;
        this.draftSavedId = this.applied.savedId ?? null;
        this.text.value = this.applied.text;
        this.rememberDraftBaseline();
        this.renderDraftBase();
        this.editor.showModal();
        this.library.open();
        this.refreshDraft();
        this.text.focus({preventScroll: true});
        // Assigning a textarea value can move the caret and scrollbar to the end.
        // On each open, show the beginning without selecting or changing the text.
        this.text.setSelectionRange(0, 0);
        this.text.scrollTop = 0;
        this.text.scrollLeft = 0;
        this.syncControls();
    }

    renderDraftBase() {
        const current = this.draftVariant;
        this.base.textContent = `Utgångspunkt: ${current.label} (version ${current.version})`;
        if (this.draftOriginVersion !== current.version) {
            this.base.textContent += `. Sparad med version ${this.draftOriginVersion}; den egna texten behålls.`;
        }
    }

    rememberDraftBaseline() {
        this.draftBaseline = {text: normalizeEditorialPrompt(this.text.value),
            id: this.draftVariant.id, version: this.draftOriginVersion};
    }

    draftChanged() {
        return !!this.draftBaseline && (normalizeEditorialPrompt(this.text.value) !== this.draftBaseline.text
            || this.draftVariant.id !== this.draftBaseline.id || this.draftOriginVersion !== this.draftBaseline.version);
    }

    loadSavedDraft(record) {
        if (!this.editor.open || this.locked) return;
        const variant = this.catalog.variants.find(item => item.id === record.base_id);
        if (!variant) return; // Library validation already rejects unknown ids.
        this.draftVariant = variant;
        this.draftOriginVersion = record.base_version;
        this.draftSavedId = record.id;
        this.text.value = record.text;
        this.rememberDraftBaseline();
        this.renderDraftBase();
        this.refreshDraft();
    }

    refreshDraft() {
        if (!this.editor.open || !this.draftVariant) return;
        const max = this.catalog.max_prompt_chars;
        const problem = validateEditorialPrompt(this.text.value, max);
        this.count.textContent = `${countPromptCharacters(this.text.value).toLocaleString("sv-SE")} / ${max.toLocaleString("sv-SE")} tecken`;
        this.error.textContent = problem;
        this.text.setAttribute("aria-invalid", problem ? "true" : "false");
        this.applyButton.disabled = !!problem || this.locked;
        this.library.updateControls();
    }

    resetDraft() {
        if (!this.editor.open || !this.draftVariant || this.locked || this.library.confirmDialog.open) return;
        this.text.value = this.draftVariant.editable_prompt;
        this.draftOriginVersion = this.draftVariant.version;
        this.library.resetLink();
        this.renderDraftBase();
        this.refreshDraft();
    }

    clearDraft() {
        this.library.close();
        this.draftVariant = null;
        this.draftOriginVersion = null;
        this.draftSavedId = null;
        this.draftBaseline = null;
        this.text.value = "";
        this.error.textContent = "";
        this.count.textContent = "";
        this.applyButton.disabled = true;
        this.text.removeAttribute("aria-invalid");
    }

    dismissEditor() {
        if (!this.editor.open) return;
        this.clearDraft();
        this.editor.close();
        this.syncControls();
        if (!this.locked) this.editButton.focus();
    }

    applyDraft() {
        if (this.locked || !this.editor.open || !this.draftVariant || this.library.confirmDialog.open) return;
        if (validateEditorialPrompt(this.text.value, this.catalog.max_prompt_chars)) {
            this.refreshDraft();
            return;
        }
        const text = normalizeEditorialPrompt(this.text.value);
        const variant = this.draftVariant;
        const linked = this.library.linked();
        this.applied = Object.freeze({variant, text, customized: text !== variant.editable_prompt,
            originVersion: this.draftOriginVersion, savedId: linked?.id ?? null,
            savedName: linked?.name ?? null, savedTextDiffers: !!linked && text !== linked.text});
        this.dismissEditor();
        this.renderApplied();
    }

    submission() {
        if (!this.canSubmit()) return null;
        const {variant, text, customized} = this.applied;
        return Object.freeze({
            id: variant.id, version: variant.version, policyVersion: this.catalog.policy_version,
            override: customized ? text : null
        });
    }

    lock() {
        this.locked = true;
        this.syncControls();
        return () => {
            this.locked = false;
            this.syncControls();
        };
    }
}
