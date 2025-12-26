const INTEGER_INPUT_REGEX = /^-?\d*$/;
const INTEGER_COMMIT_REGEX = /^-?\d+$/;
const DECIMAL_INPUT_REGEX = /^-?\d*(?:\.\d*)?$/;
const DECIMAL_COMMIT_REGEX = /^-?(?:\d+|\d*\.\d+)$/;

const normalizeIntegerValue = (value: string): string => {
    const trimmed = value.trim();

    if (trimmed === "") {
        return "";
    }

    if (INTEGER_COMMIT_REGEX.test(trimmed)) {
        return trimmed;
    }

    return "";
};

const normalizeDecimalValue = (value: string): string => {
    const trimmed = value.trim();

    if (trimmed === "") {
        return "";
    }

    if (DECIMAL_COMMIT_REGEX.test(trimmed)) {
        return trimmed;
    }

    if (/^-?\d+\.$/.test(trimmed)) {
        return trimmed.slice(0, -1);
    }

    if (/^-?\.\d+$/.test(trimmed)) {
        return trimmed.startsWith("-") ? `-0.${trimmed.slice(2)}` : `0.${trimmed.slice(1)}`;
    }

    return "";
};

class CustomNumberEditor {
    el: HTMLInputElement;
    lastValidValue: string;
    lastCommittedValue: string;

    constructor(props) {
        const el = document.createElement("input");
        const rawValue = props?.value === null || props?.value === undefined ? "" : String(props.value);
        const normalizedInitial = normalizeDecimalValue(rawValue);

        el.type = "text";
        el.inputMode = "decimal";
        el.autocomplete = "off";
        el.spellcheck = false;
        el.className = "tui-grid-content-text";
        el.value = normalizedInitial;

        this.el = el;
        this.lastValidValue = normalizedInitial;
        this.lastCommittedValue = normalizedInitial;

        el.addEventListener("input", () => {
            const value = el.value;

            if (value === "") {
                this.lastValidValue = "";
                this.lastCommittedValue = "";
                return;
            }

            if (!DECIMAL_INPUT_REGEX.test(value)) {
                el.value = this.lastValidValue;
                return;
            }

            this.lastValidValue = value;
            const normalized = normalizeDecimalValue(value);
            if (normalized !== "") {
                this.lastCommittedValue = normalized;
            }
        });

        el.addEventListener("blur", () => {
            const value = el.value;

            if (value === "") {
                this.lastValidValue = "";
                this.lastCommittedValue = "";
                return;
            }

            const normalized = normalizeDecimalValue(value);

            if (normalized !== "") {
                el.value = normalized;
                this.lastValidValue = normalized;
                this.lastCommittedValue = normalized;
            } else {
                el.value = this.lastCommittedValue;
                this.lastValidValue = this.lastCommittedValue;
            }
        });
    }

    getElement() {
        return this.el;
    }

    getValue() {
        return normalizeDecimalValue(this.el.value) || "";
    }

    mounted() {
        window.requestAnimationFrame(() => {
            this.el.focus();
            if (typeof this.el.setSelectionRange === "function") {
                const length = this.el.value.length;
                this.el.setSelectionRange(length, length);
            }
        });
    }
}

class CustomIntegerEditor {
    el: HTMLInputElement;
    lastValidValue: string;
    lastCommittedValue: string;
    constructor(props) {
        const el = document.createElement("input");
        const rawValue = props?.value === null || props?.value === undefined ? "" : String(props.value);
        const normalizedInitial = normalizeIntegerValue(rawValue);

        el.type = "text";
        el.inputMode = "numeric";
        el.autocomplete = "off";
        el.spellcheck = false;
        el.className = "tui-grid-content-text";
        el.value = normalizedInitial;

        this.el = el;
        this.lastValidValue = normalizedInitial;
        this.lastCommittedValue = normalizedInitial;

        el.addEventListener("input", () => {
            const value = el.value;

            if (value === "") {
                this.lastValidValue = "";
                this.lastCommittedValue = "";
                return;
            }

            if (!INTEGER_INPUT_REGEX.test(value)) {
                el.value = this.lastValidValue;
                return;
            }

            this.lastValidValue = value;
            const normalized = normalizeIntegerValue(value);
            if (normalized !== "") {
                this.lastCommittedValue = normalized;
            }
        });

        el.addEventListener("blur", () => {
            const value = el.value;

            if (value === "") {
                this.lastValidValue = "";
                this.lastCommittedValue = "";
                return;
            }

            const normalized = normalizeIntegerValue(value);

            if (normalized !== "") {
                el.value = normalized;
                this.lastValidValue = normalized;
                this.lastCommittedValue = normalized;
            } else {
                el.value = this.lastCommittedValue;
                this.lastValidValue = this.lastCommittedValue;
            }
        });
    }

    getElement() {
        return this.el;
    }

    getValue() {
        return normalizeIntegerValue(this.el.value) || "";
    }

    mounted() {
        window.requestAnimationFrame(() => {
            this.el.focus();
            if (typeof this.el.setSelectionRange === "function") {
                const length = this.el.value.length;
                this.el.setSelectionRange(length, length);
            }
        });
    }
}

export { CustomIntegerEditor, CustomNumberEditor };
