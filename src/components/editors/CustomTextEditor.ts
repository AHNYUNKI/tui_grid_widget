class CustomTextEditor {
    el: HTMLInputElement;

    constructor(props) {
        const el = document.createElement("input");

        el.type = "text";
        el.autocomplete = "off";
        el.spellcheck = false;
        el.className = "tui-grid-content-text";
        el.value = typeof props?.value === "string" ? props.value : props?.value ?? "";

        this.el = el;
    }

    getElement(): HTMLInputElement {
        return this.el;
    }

    getValue(): string {
        return this.el.value ?? "";
    }

    mounted(): void {
        window.requestAnimationFrame(() => {
            this.el.focus();
            if (typeof this.el.setSelectionRange === "function") {
                const length = this.el.value.length;
                this.el.setSelectionRange(length, length);
            }
        });
    }
}

export default CustomTextEditor;
