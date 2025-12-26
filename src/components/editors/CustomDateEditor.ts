const DATE_VALUE_REGEX = /^\d{8}$/;
const DATE_INPUT_REGEX = /^\d{4}-\d{2}-\d{2}$/;

const toDateInputValue = (value: string | undefined | null): string => {
    const trimmed = typeof value === "string" ? value.trim() : "";

    if (!trimmed) {
        return "";
    }

    if (DATE_INPUT_REGEX.test(trimmed)) {
        return trimmed;
    }

    if (DATE_VALUE_REGEX.test(trimmed)) {
        const year = trimmed.slice(0, 4);
        const month = trimmed.slice(4, 6);
        const day = trimmed.slice(6, 8);
        return `${year}-${month}-${day}`;
    }

    return "";
};

const fromDateInputValue = (value: string | undefined | null): string => {
    const trimmed = typeof value === "string" ? value.trim() : "";

    if (!trimmed) {
        return "";
    }

    if (DATE_INPUT_REGEX.test(trimmed)) {
        return trimmed.replace(/-/g, "");
    }

    if (DATE_VALUE_REGEX.test(trimmed)) {
        return trimmed;
    }

    return "";
};

class CustomDateEditor {
    el: HTMLInputElement;

    constructor(props) {
        const el = document.createElement("input");

        el.type = "date";
        el.value = toDateInputValue(props?.value as string);
        el.className = "tui-grid-content-text";
        el.style.height = "26px";

        this.el = el;
    }

    getElement() {
        return this.el;
    }

    getValue() {
        return fromDateInputValue(this.el.value);
    }

    mounted() {
        this.el.select();
    }
}

export default CustomDateEditor;
