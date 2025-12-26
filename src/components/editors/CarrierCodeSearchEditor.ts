import type { CellEditor, CellEditorProps } from "tui-grid/types/editor";

interface CarrierSelectionPayload {
    rowId: string;
    columnCode: string;
    code: string;
    name: string;
}

interface CarrierEditorOptions {
    rowIdKey?: string;
    apiPath?: string;
    onCarrierSelected?: (payload: CarrierSelectionPayload) => void;
    selectedValueField?: "code" | "name";
}

interface CarrierOption {
    code: string;
    name: string;
}

const MIN_QUERY_LENGTH = 1;
const SEARCH_DEBOUNCE_MS = 250;
const DEFAULT_ROW_ID_KEY = "__ndgwRowId";
const DEFAULT_API_PATH = "/api/v1/carrier";
const DROPDOWN_WIDTH_FACTOR = 3;
const DROPDOWN_GAP_PX = 12;
const DROPDOWN_VIEWPORT_PADDING_PX = 8;
const DROPDOWN_MAX_HEIGHT_PX = 240;
const DROPDOWN_MIN_HEIGHT_PX = 120;

const normalizeOptions = (data: any): CarrierOption[] => {
    const items: CarrierOption[] = [];
    const rawList = Array.isArray(data)
        ? data
        : Array.isArray(data?.items)
        ? data.items
        : Array.isArray(data?.data)
        ? data.data
        : [];

    const toStringSafe = (value: any): string => {
        if (value === null || value === undefined) {
            return "";
        }
        return String(value);
    };

    const seen = new Set<string>();

    rawList.forEach(raw => {
        if (!raw || typeof raw !== "object") {
            return;
        }

        const codeCandidate =
            raw.bizptnr_code ??
            raw.bizptnrCode ??
            raw.BIZPTNR_CODE ??
            raw.bizptnrCd ??
            raw.bizptnr_cd ??
            raw.BIZPTNR_CD ??
            raw.carrierCode ??
            raw.carrier_code ??
            raw.carrierCd ??
            raw.carrier_cd ??
            raw.code ??
            raw.CODE ??
            raw.CarrierCode ??
            raw.CARRIER_CODE ??
            raw.CarrierCd ??
            raw.CARRIER_CD;
        const nameCandidate =
            raw.bizptnr_name ??
            raw.bizptnrName ??
            raw.BIZPTNR_NAME ??
            raw.carrierName ??
            raw.carrier_name ??
            raw.carrierNm ??
            raw.carrier_nm ??
            raw.name ??
            raw.NAME ??
            raw.CarrierName ??
            raw.CARRIER_NAME ??
            raw.CarrierNm ??
            raw.CARRIER_NM ??
            "";

        const code = toStringSafe(codeCandidate).trim();
        if (!code || seen.has(code)) {
            return;
        }

        const name = toStringSafe(nameCandidate).trim() || code;
        items.push({ code, name });
        seen.add(code);
    });

    return items;
};

class CarrierCodeSearchEditor implements CellEditor {
    private readonly props: CellEditorProps;
    private readonly options: CarrierEditorOptions;
    private readonly rowIdKey: string;
    private readonly selectedValueField: "code" | "name";

    private readonly container: HTMLDivElement;
    private readonly inputEl: HTMLInputElement;
    private readonly dropdownEl: HTMLDivElement;
    private readonly listEl: HTMLUListElement;
    private readonly statusEl: HTMLDivElement;

    private searchTimer: number | null = null;
    private abortController: AbortController | null = null;

    private results: CarrierOption[] = [];
    private highlightedIndex = -1;
    private selectedOption: CarrierOption | null = null;
    private isDropdownOpen = false;

    private readonly handleDocumentMouseDown: (event: MouseEvent) => void;
    private readonly repositionDropdown: () => void;

    constructor(props: CellEditorProps) {
        this.props = props;
        this.options = (props?.columnInfo?.editor?.options as CarrierEditorOptions) ?? {};
        this.rowIdKey =
            typeof this.options.rowIdKey === "string" && this.options.rowIdKey
                ? this.options.rowIdKey
                : DEFAULT_ROW_ID_KEY;
        this.selectedValueField = this.options.selectedValueField === "name" ? "name" : "code";

        this.container = document.createElement("div");
        this.container.className = "ndgw-carrier-editor";

        this.inputEl = document.createElement("input");
        this.inputEl.type = "text";
        this.inputEl.autocomplete = "off";
        this.inputEl.spellcheck = false;
        this.inputEl.className = "ndgw-carrier-editor__input tui-grid-content-text";
        const initialValue =
            this.props.value === null || this.props.value === undefined ? "" : String(this.props.value);
        this.inputEl.value = initialValue;

        this.dropdownEl = document.createElement("div");
        this.dropdownEl.className = "ndgw-carrier-editor__dropdown ndgw-carrier-editor__dropdown--hidden";

        this.statusEl = document.createElement("div");
        this.statusEl.className = "ndgw-carrier-editor__status";
        this.statusEl.textContent = "Enter a search term";

        this.listEl = document.createElement("ul");
        this.listEl.className = "ndgw-carrier-editor__list";

        this.dropdownEl.appendChild(this.statusEl);
        this.dropdownEl.appendChild(this.listEl);

        this.container.appendChild(this.inputEl);
        this.container.appendChild(this.dropdownEl);

        this.handleDocumentMouseDown = this.handleOutsideClick.bind(this);
        this.repositionDropdown = this.updateDropdownPosition.bind(this);

        this.bindEvents();
    }

    private bindEvents(): void {
        this.inputEl.addEventListener("focus", () => {
            this.openDropdown();
            if (this.inputEl.value.trim().length >= MIN_QUERY_LENGTH) {
                this.queueSearch(this.inputEl.value.trim());
            } else {
                this.setStatus("Enter a search term");
                this.setResults([]);
            }
        });

        this.inputEl.addEventListener("input", () => {
            const query = this.inputEl.value.trim();
            if (!query) {
                this.setStatus("Enter a search term");
                this.setResults([]);
                this.highlightedIndex = -1;
                this.selectedOption = null;
                this.notifySelection({ code: "", name: "" }, false);
                return;
            }

            if (query.length < MIN_QUERY_LENGTH) {
                this.setStatus("Enter at least one character");
                this.setResults([]);
                this.highlightedIndex = -1;
                return;
            }

            this.queueSearch(query);
        });

        this.inputEl.addEventListener("keydown", event => {
            if (event.key === "ArrowDown") {
                event.preventDefault();
                if (!this.isDropdownOpen) {
                    this.openDropdown();
                }
                this.moveHighlight(1);
                return;
            }

            if (event.key === "ArrowUp") {
                event.preventDefault();
                if (!this.isDropdownOpen) {
                    this.openDropdown();
                }
                this.moveHighlight(-1);
                return;
            }

            if (event.key === "Enter") {
                if (this.isDropdownOpen && this.highlightedIndex > -1) {
                    event.preventDefault();
                    this.selectHighlighted();
                    return;
                }
            }

            if (event.key === "Escape") {
                event.preventDefault();
                this.closeDropdown();
                return;
            }

            if (typeof this.props.portalEditingKeydown === "function") {
                this.props.portalEditingKeydown(event);
            }
        });

        this.listEl.addEventListener("mousedown", event => {
            event.preventDefault();
            const target = event.target as HTMLElement;
            const item = target.closest("li[data-index]") as HTMLLIElement | null;
            if (!item) {
                return;
            }
            const index = Number(item.dataset.index);
            this.selectByIndex(index);
        });

        this.listEl.addEventListener("mousemove", event => {
            const target = event.target as HTMLElement;
            const item = target.closest("li[data-index]") as HTMLLIElement | null;
            if (!item) {
                return;
            }
            const index = Number(item.dataset.index);
            if (!Number.isNaN(index)) {
                this.setHighlight(index);
            }
        });

        document.addEventListener("mousedown", this.handleDocumentMouseDown, true);
    }

    private queueSearch(query: string): void {
        if (this.searchTimer !== null) {
            window.clearTimeout(this.searchTimer);
            this.searchTimer = null;
        }

        this.searchTimer = window.setTimeout(() => {
            this.performSearch(query);
        }, SEARCH_DEBOUNCE_MS);
    }

    private performSearch(query: string): void {
        if (!query) {
            this.setResults([]);
            this.setStatus("Enter a search term");
            return;
        }

        if (this.abortController) {
            this.abortController.abort();
        }

        this.abortController = typeof AbortController !== "undefined" ? new AbortController() : null;
        this.setStatus("Searching...");
        this.openDropdown();

        const path =
            typeof this.options.apiPath === "string" && this.options.apiPath ? this.options.apiPath : DEFAULT_API_PATH;
        const url = `${path}?query=${encodeURIComponent(query)}`;

        const fetchOptions: RequestInit = {};
        if (this.abortController) {
            fetchOptions.signal = this.abortController.signal;
        }

        if (typeof fetch !== "function") {
            this.setStatus("Search is not available");
            this.setResults([]);
            return;
        }

        fetch(url, fetchOptions)
            .then(response => {
                if (!response.ok) {
                    throw new Error(`HTTP ${response.status}`);
                }
                return response.json();
            })
            .then(json => {
                const options = normalizeOptions(json);
                if (!options.length) {
                    this.setStatus("No results found");
                } else {
                    this.setStatus(`${options.length} result${options.length === 1 ? "" : "s"}`);
                }
                this.setResults(options);
            })
            .catch(error => {
                if (error?.name === "AbortError") {
                    return;
                }
                this.setStatus("Unexpected error during search");
                this.setResults([]);
            });
    }

    private setResults(results: CarrierOption[]): void {
        this.results = results;
        this.listEl.innerHTML = "";

        results.forEach((result, index) => {
            const item = document.createElement("li");
            item.className = "ndgw-carrier-editor__item";
            item.dataset.index = String(index);

            const code = document.createElement("span");
            code.className = "ndgw-carrier-editor__item-code";
            code.textContent = result.code;

            const name = document.createElement("span");
            name.className = "ndgw-carrier-editor__item-name";
            name.textContent = result.name || "\u00A0";

            item.appendChild(code);
            item.appendChild(name);
            this.listEl.appendChild(item);
        });

        if (results.length) {
            this.setHighlight(0);
        } else {
            this.highlightedIndex = -1;
        }

        this.updateDropdownPosition();
    }

    private setHighlight(index: number): void {
        if (!this.results.length) {
            this.highlightedIndex = -1;
            return;
        }

        const boundedIndex = Math.max(0, Math.min(index, this.results.length - 1));
        if (this.highlightedIndex === boundedIndex) {
            return;
        }

        const previous = this.listEl.querySelector(`li[data-index="${this.highlightedIndex}"]`);
        if (previous) {
            previous.classList.remove("ndgw-carrier-editor__item--active");
        }

        const next = this.listEl.querySelector(`li[data-index="${boundedIndex}"]`);
        if (next) {
            next.classList.add("ndgw-carrier-editor__item--active");
        }

        this.highlightedIndex = boundedIndex;
    }

    private moveHighlight(delta: number): void {
        if (!this.results.length) {
            return;
        }
        const nextIndex = this.highlightedIndex === -1 ? 0 : this.highlightedIndex + delta;
        const bounded = ((nextIndex % this.results.length) + this.results.length) % this.results.length;
        this.setHighlight(bounded);
    }

    private selectHighlighted(): void {
        if (this.highlightedIndex < 0 || this.highlightedIndex >= this.results.length) {
            return;
        }
        this.selectByIndex(this.highlightedIndex);
    }

    private selectByIndex(index: number): void {
        if (index < 0 || index >= this.results.length) {
            return;
        }
        const option = this.results[index];
        this.applySelection(option, true);
    }

    private applySelection(option: CarrierOption, commit: boolean): void {
        this.selectedOption = option;
        this.inputEl.value = this.getDisplayValue(option);
        this.notifySelection(option, true);

        if (commit) {
            this.closeDropdown();
            window.requestAnimationFrame(() => {
                if (typeof this.props.grid.finishEditing === "function") {
                    this.props.grid.finishEditing();
                }
            });
        }
    }

    private getDisplayValue(option: CarrierOption | null): string {
        if (!option) {
            return "";
        }
        const primary = this.selectedValueField === "name" ? option.name : option.code;
        if (typeof primary === "string" && primary.trim().length > 0) {
            return primary.trim();
        }
        return option.code;
    }

    private notifySelection(option: CarrierOption, triggerUiUpdate: boolean): void {
        if (typeof this.options.onCarrierSelected !== "function") {
            return;
        }

        const row = this.props.grid.getRow(this.props.rowKey) as Record<string, any> | undefined;
        if (!row) {
            return;
        }

        const rowId = row[this.rowIdKey];
        if (typeof rowId !== "string") {
            return;
        }

        const payload: CarrierSelectionPayload = {
            rowId,
            columnCode: this.props.columnInfo.name,
            code: option.code,
            name: option.name
        };

        if (!triggerUiUpdate) {
            // Still ensure name cleared if needed
            this.options.onCarrierSelected(payload);
            return;
        }

        this.options.onCarrierSelected(payload);
    }

    private setStatus(message: string): void {
        this.statusEl.textContent = message;
        this.updateDropdownPosition();
    }

    private openDropdown(): void {
        if (this.isDropdownOpen) {
            this.updateDropdownPosition();
            return;
        }
        this.isDropdownOpen = true;
        this.dropdownEl.classList.remove("ndgw-carrier-editor__dropdown--hidden");
        this.updateDropdownPosition();
        window.addEventListener("resize", this.repositionDropdown);
        window.addEventListener("scroll", this.repositionDropdown, true);
    }

    private closeDropdown(): void {
        if (!this.isDropdownOpen) {
            return;
        }
        this.dropdownEl.classList.add("ndgw-carrier-editor__dropdown--hidden");
        this.isDropdownOpen = false;
        this.detachDropdownListeners();
        this.dropdownEl.style.top = "";
        this.dropdownEl.style.left = "";
        this.dropdownEl.style.width = "";
        this.dropdownEl.style.maxHeight = "";
        this.listEl.style.maxHeight = "";
    }

    private detachDropdownListeners(): void {
        window.removeEventListener("resize", this.repositionDropdown);
        window.removeEventListener("scroll", this.repositionDropdown, true);
    }

    private updateDropdownPosition(): void {
        if (!this.isDropdownOpen || !this.container.isConnected) {
            return;
        }

        const inputRect = this.inputEl.getBoundingClientRect();
        const viewportWidth = window.innerWidth || document.documentElement.clientWidth || 0;
        const viewportHeight = window.innerHeight || document.documentElement.clientHeight || 0;

        if (viewportWidth === 0 || viewportHeight === 0) {
            return;
        }

        const maxAllowedWidth = Math.max(inputRect.width, viewportWidth - DROPDOWN_VIEWPORT_PADDING_PX * 2);
        let dropdownWidth = Math.min(inputRect.width * DROPDOWN_WIDTH_FACTOR, maxAllowedWidth);
        dropdownWidth = Math.max(inputRect.width, dropdownWidth);

        const halfExtraWidth = (dropdownWidth - inputRect.width) / 2;
        let left = inputRect.left - halfExtraWidth;
        left = Math.max(DROPDOWN_VIEWPORT_PADDING_PX, Math.min(left, viewportWidth - DROPDOWN_VIEWPORT_PADDING_PX - dropdownWidth));

        const spaceBelow = viewportHeight - inputRect.bottom - DROPDOWN_GAP_PX - DROPDOWN_VIEWPORT_PADDING_PX;
        const spaceAbove = inputRect.top - DROPDOWN_GAP_PX - DROPDOWN_VIEWPORT_PADDING_PX;

        let openUpward = spaceAbove > spaceBelow && spaceAbove > DROPDOWN_MIN_HEIGHT_PX;
        let maxHeight = openUpward
            ? Math.min(DROPDOWN_MAX_HEIGHT_PX, Math.max(0, spaceAbove))
            : Math.min(DROPDOWN_MAX_HEIGHT_PX, Math.max(0, spaceBelow));

        if (!openUpward && maxHeight < DROPDOWN_MIN_HEIGHT_PX && spaceAbove > spaceBelow) {
            openUpward = true;
            maxHeight = Math.min(DROPDOWN_MAX_HEIGHT_PX, Math.max(0, spaceAbove));
        }

        if (maxHeight <= 0) {
            maxHeight = Math.min(DROPDOWN_MAX_HEIGHT_PX, viewportHeight - DROPDOWN_VIEWPORT_PADDING_PX * 2);
        }

        let top: number;
        if (openUpward) {
            top = Math.max(
                DROPDOWN_VIEWPORT_PADDING_PX,
                inputRect.top - DROPDOWN_GAP_PX - maxHeight
            );
        } else {
            top = Math.min(
                Math.max(DROPDOWN_VIEWPORT_PADDING_PX, inputRect.bottom + DROPDOWN_GAP_PX),
                viewportHeight - DROPDOWN_VIEWPORT_PADDING_PX - maxHeight
            );
        }

        if (top < DROPDOWN_VIEWPORT_PADDING_PX) {
            top = DROPDOWN_VIEWPORT_PADDING_PX;
        }
        if (top + maxHeight > viewportHeight - DROPDOWN_VIEWPORT_PADDING_PX) {
            top = Math.max(DROPDOWN_VIEWPORT_PADDING_PX, viewportHeight - DROPDOWN_VIEWPORT_PADDING_PX - maxHeight);
        }

        const statusHeight = this.statusEl.offsetHeight || 0;
        const listMaxHeight = Math.max(32, maxHeight - statusHeight);

        this.dropdownEl.style.top = `${top}px`;
        this.dropdownEl.style.left = `${left}px`;
        this.dropdownEl.style.width = `${dropdownWidth}px`;
        this.dropdownEl.style.maxHeight = `${maxHeight}px`;
        this.listEl.style.maxHeight = `${listMaxHeight}px`;
    }

    moveDropdownLayer(_gridRect?: unknown): void {
        this.updateDropdownPosition();
    }

    private handleOutsideClick(event: MouseEvent): void {
        const target = event.target as HTMLElement;
        if (!this.container.contains(target)) {
            this.closeDropdown();
        }
    }

    getElement(): HTMLElement {
        return this.container;
    }

    getValue(): string {
        const raw = this.inputEl.value.trim();
        if (!raw) {
            this.selectedOption = null;
            this.notifySelection({ code: "", name: "" }, false);
            return "";
        }

        if (this.selectedOption) {
            const selectedValue = this.getDisplayValue(this.selectedOption);
            if (selectedValue === raw) {
                this.notifySelection(this.selectedOption, false);
                return selectedValue;
            }
        }

        const matched = this.results.find(result => this.getDisplayValue(result) === raw);
        if (matched) {
            this.selectedOption = matched;
            this.notifySelection(matched, false);
            return this.getDisplayValue(matched);
        }

        const fallbackPayload =
            this.selectedValueField === "name" ? { code: raw, name: raw } : { code: raw, name: "" };
        this.notifySelection(fallbackPayload, false);
        return raw;
    }

    mounted(): void {
        window.requestAnimationFrame(() => {
            this.inputEl.focus();
            this.inputEl.select();
        });
    }

    beforeDestroy(): void {
        if (this.searchTimer !== null) {
            window.clearTimeout(this.searchTimer);
            this.searchTimer = null;
        }
        if (this.abortController) {
            this.abortController.abort();
        }
        this.detachDropdownListeners();
        document.removeEventListener("mousedown", this.handleDocumentMouseDown, true);
    }
}

export default CarrierCodeSearchEditor;
