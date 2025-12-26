import { ReactElement, createElement, useCallback, useEffect, useMemo, useRef, useState } from "react";
import { ActionValue, ValueStatus } from "mendix";
import "tui-grid/dist/tui-grid.css";
import "tui-date-picker/dist/tui-date-picker.css";
import Grid from "tui-grid";
import * as Excel from "exceljs";

import { NewDataGridWidgetContainerProps } from "typings/NewDataGridWidgetProps";
import { ColumnOptions } from "tui-grid/types/store/column";
import { OptColumn, OptRowHeader } from "tui-grid/types/options";
import { Filter, FilterState, OperatorType, FilterOptionType } from "tui-grid/types/store/filterLayerState";
import { SortState } from "tui-grid/types/store/data";
import { CustomIntegerEditor, CustomNumberEditor } from "./editors/CustomNumberEditor";
import CustomTextEditor from "./editors/CustomTextEditor";
import CarrierCodeSearchEditor from "./editors/CarrierCodeSearchEditor";
import { OppOwnerRenderer, OppOwnerTeamRenderer } from "./renderers/OppRenderer";
import BizModeRenderer from "./renderers/BizModeRenderer";

interface GridColumn {
    order: number;
    title: string;
    code: string;
    visible: boolean;
    initiallyVisible?: boolean;
    editable: boolean;
    initialEditable?: boolean;
    width?: number;
    minWidth?: number;
    valueType?: string;
    groupName?: string;
    alignment?: "left" | "center" | "right";
    frozen?: boolean;
}

type SplitSide = "left" | "right";

type SyncedFilterState = Array<{
    columnName: string;
    operator?: OperatorType;
    type?: FilterOptionType;
    state: FilterState[];
}>;

type PerformanceMetadata = Record<string, unknown>;
type PerformanceMetadataInput<T> = PerformanceMetadata | ((result: T | undefined) => PerformanceMetadata);

interface PerformanceEntry {
    label: string;
    duration: number;
    timestamp: number;
    meta?: PerformanceMetadata;
}

interface ConsolePerformanceLogger {
    readonly gridId?: string;
    isEnabled(): boolean;
    enable(): void;
    disable(): void;
    measureSync<T>(label: string, fn: () => T, meta?: PerformanceMetadataInput<T>): T;
    measureAsync<T>(label: string, fn: () => Promise<T>, meta?: PerformanceMetadataInput<T>): Promise<T>;
    getEntries(): PerformanceEntry[];
    reset(): void;
    print(): void;
}

const now = (): number => {
    if (typeof performance !== "undefined" && typeof performance.now === "function") {
        return performance.now();
    }
    return Date.now();
};

const createConsolePerformanceLogger = (gridId: string | undefined): ConsolePerformanceLogger => {
    let enabled = true;
    const entries: PerformanceEntry[] = [];

    const addEntry = (label: string, duration: number, meta?: PerformanceMetadata) => {
        const entry: PerformanceEntry = {
            label,
            duration,
            meta,
            timestamp: Date.now()
        };
        entries.push(entry);
    };

    function resolveMeta<T>(
        metaInput: PerformanceMetadataInput<T> | undefined,
        result: T | undefined
    ): PerformanceMetadata | undefined {
        if (!metaInput) {
            return undefined;
        }
        if (typeof metaInput === "function") {
            try {
                return metaInput(result);
            } catch (metaError) {
                void metaError;
                return undefined;
            }
        }
        return metaInput;
    }

    function measureSync<T>(label: string, fn: () => T, meta?: PerformanceMetadataInput<T>): T {
        if (!enabled) {
            return fn();
        }
        const start = now();
        let result: T | undefined;
        let hasResult = false;
        try {
            result = fn();
            hasResult = true;
            return result;
        } finally {
            if (enabled) {
                const duration = now() - start;
                addEntry(label, duration, resolveMeta(meta, hasResult ? result : undefined));
            }
        }
    }

    async function measureAsync<T>(
        label: string,
        fn: () => Promise<T>,
        meta?: PerformanceMetadataInput<T>
    ): Promise<T> {
        if (!enabled) {
            return fn();
        }
        const start = now();
        let result: T | undefined;
        let hasResult = false;
        try {
            result = await fn();
            hasResult = true;
            return result;
        } finally {
            if (enabled) {
                const duration = now() - start;
                addEntry(label, duration, resolveMeta(meta, hasResult ? result : undefined));
            }
        }
    }

    const enable = () => {
        if (enabled) {
            return;
        }
        enabled = true;
    };

    const disable = () => {
        if (!enabled) {
            return;
        }
        enabled = false;
    };

    const print = () => {
        /* logging disabled */
    };

    return {
        gridId,
        isEnabled: () => enabled,
        enable,
        disable,
        measureSync,
        measureAsync,
        getEntries: () =>
            entries.map(entry => ({
                ...entry,
                meta: entry.meta ? { ...entry.meta } : undefined
            })),
        reset: () => {
            entries.length = 0;
        },
        print
    };
};

const ROW_ID_KEY = "__ndgwRowId";
const VALID_ERRORS_PROPERTY = "VALID_ERRORS";
const RFQ_LANE_COLUMN_CODE = "RFQ_LANID";
const VALIDATION_ERROR_CLASS = "ndgw-cell--validation-error";
const ADJUST_NEEDED_CLASS = "ndgw-row--adjust-needed";
const VALID_ERROR_DELIMITER = "_RFQ_";
const DEFAULT_ROW_HEIGHT = 25;
const DEFAULT_COLUMN_MIN_WIDTH = 130;
const HEADER_HORIZONTAL_PADDING = 64;
const APPROX_SINGLE_CHAR_WIDTH = 8;
const APPROX_WIDE_CHAR_WIDTH = 16;
const HEADER_FONT_FALLBACK = "600 12px/1.4 sans-serif";
const SPLIT_HEADER_HEIGHT = 96;
const SINGLE_HEADER_HEIGHT = 64;
const MIN_HEADER_HEIGHT = 32;
const CARRIER_CODE_COLUMN_CODE = "CARRIER_CODE";
const CARRIER_CODE_PLACEHOLDER = "*";
const TENDER_ADJUST_CODE = "TENDER_ADJUSTMENTPROGRESS";
const RFQ_CONTAINER_TYPE_COLUMN_CODE = "RFQ_CNTLX";
const RFQ_CONTAINER_QUANTITY_COLUMN_CODE = "RFQ_CNTRQ";
const TENDER_TEU_VALUE_TYPE = "TENDER_TEU";
const ADJUST_LANE_STORAGE_KEY = "ndgw.adjustLaneHighlights"; // @REMOVE 임시 코드

let textMeasureCanvas: HTMLCanvasElement | null = null;
let textMeasureContext: CanvasRenderingContext2D | null = null;

const WIDE_CHARACTER_REGEX =
    /[\u1100-\u115F\uA960-\uA97F\uAC00-\uD7A3\u3130-\u318F\u4E00-\u9FFF\u3040-\u30FF\u31F0-\u31FF\uFF01-\uFF60]/;

const ensureHeaderMeasureContext = (): CanvasRenderingContext2D | null => {
    if (typeof document === "undefined") {
        return null;
    }

    if (!textMeasureCanvas) {
        textMeasureCanvas = document.createElement("canvas");
    }
    if (!textMeasureContext) {
        textMeasureContext = textMeasureCanvas.getContext("2d");
    }

    if (!textMeasureContext) {
        return null;
    }

    if (typeof window !== "undefined" && typeof window.getComputedStyle === "function") {
        const headerSample =
            document.querySelector(".tui-grid .tui-grid-header-area .tui-grid-cell") ?? document.body ?? null;
        if (headerSample) {
            const font = window.getComputedStyle(headerSample).font || HEADER_FONT_FALLBACK;
            if (font) {
                textMeasureContext.font = font;
                return textMeasureContext;
            }
        }
    }

    textMeasureContext.font = HEADER_FONT_FALLBACK;
    return textMeasureContext;
};

const approximateTextWidth = (text: string): number => {
    return Array.from(text).reduce((width, char) => {
        return width + (WIDE_CHARACTER_REGEX.test(char) ? APPROX_WIDE_CHAR_WIDTH : APPROX_SINGLE_CHAR_WIDTH);
    }, 0);
};

const measureHeaderTextWidth = (text: string): number => {
    const trimmed = text?.trim() ?? "";
    if (!trimmed) {
        return 0;
    }

    const context = ensureHeaderMeasureContext();
    if (!context) {
        return approximateTextWidth(trimmed);
    }

    const metrics = context.measureText(trimmed);
    if (Number.isFinite(metrics.width)) {
        return metrics.width;
    }

    return approximateTextWidth(trimmed);
};

const getAutoWidthForColumn = (column: GridColumn): number => {
    const headerText = column.title ?? column.code ?? "";
    const longestLine = headerText
        .split(/\r?\n/)
        .reduce((longest, line) => (line.length > longest.length ? line : longest), "");
    const textWidth = measureHeaderTextWidth(longestLine);
    const baseMinWidth =
        typeof column.minWidth === "number" && Number.isFinite(column.minWidth)
            ? column.minWidth
            : DEFAULT_COLUMN_MIN_WIDTH;
    const explicitWidth = typeof column.width === "number" && Number.isFinite(column.width) ? column.width : 0;
    const computedWidth = textWidth > 0 ? Math.ceil(textWidth + HEADER_HORIZONTAL_PADDING) : baseMinWidth;

    return Math.max(baseMinWidth, explicitWidth, computedWidth);
};

const SELECT_GB_FAK_LIST_ITEMS = [
    { text: "GB Rate", value: "GB Rate" },
    { text: "GB Rate Add-On", value: "GB Rate Add-On" },
    { text: "Named(SP)", value: "Named(SP)" },
    { text: "Named(Non-SP)", value: "Named(Non-SP)" },
    { text: "FAK", value: "FAK" }
];

const SELECT_GB_FAK_TEXT_BY_VALUE = new Map(SELECT_GB_FAK_LIST_ITEMS.map(item => [item.value, item.text]));

const SELECT_UNIT_CD_LIST_ITEMS = [
    { text: "Per Quote Unit", value: "QTY" },
    { text: "Per BL", value: "CNT" }
];

const SELECT_UNIT_CD_TEXT_BY_VALUE = new Map(SELECT_UNIT_CD_LIST_ITEMS.map(item => [item.value, item.text]));

const TENDER_CNTR_TYPE_VALUES = [
    "20DR",
    "40DR",
    "20HC",
    "40HC",
    "20RF",
    "40RF",
    "20OT",
    "40OT",
    "20NOR",
    "40NOR",
    "20FR",
    "40FR",
    "20TK",
    "40TK"
];

const TENDER_CNTR_TYPE_LIST_ITEMS = TENDER_CNTR_TYPE_VALUES.map(value => ({ text: value, value }));

const TENDER_DG_VALUES = ["DG", "NON-DG"];

const TENDER_DG_LIST_ITEMS = TENDER_DG_VALUES.map(value => ({ text: value, value }));

const TENDER_FREIGHT_TERMS_VALUES = ["CY/CY", "CY/DR", "DR/CY", "DR/DR"];

const TENDER_FREIGHT_TERMS_LIST_ITEMS = TENDER_FREIGHT_TERMS_VALUES.map(value => ({ text: value, value }));

const TENDER_INCOTERMS_VALUES = [
    "DPU",
    "EXW",
    "FCA",
    "RAS",
    "FOB",
    "CFR",
    "CIF",
    "CPT",
    "CIP",
    "DAF",
    "DES",
    "DEQ",
    "DAT",
    "DAP",
    "DDU",
    "DDP"
];

const TENDER_INCOTERMS_LIST_ITEMS = TENDER_INCOTERMS_VALUES.map(value => ({ text: value, value }));

const TENDER_PRC_MODE_VALUES = ["TRUCKING", "RAIL", "BARGE", "TRUCKING+RAIL"];

const TENDER_PRC_MODE_LIST_ITEMS = TENDER_PRC_MODE_VALUES.map(value => ({ text: value, value }));

const TENDER_ONC_MODE_VALUES = ["TRUCKING", "RAIL", "BARGE", "TRUCKING+RAIL"];

const TENDER_ONC_MODE_LIST_ITEMS = TENDER_ONC_MODE_VALUES.map(value => ({ text: value, value }));

const TENDER_TARIFF_VALUES = ["GB", "NAC", "FAK", "GUIDE"];

const TENDER_TARIFF_LIST_ITEMS = TENDER_TARIFF_VALUES.map(value => ({ text: value, value }));

const TENDER_RATE_CONDITION_VALUES = ["NNNN", "NYNY", "YNYN", "YYYY"];

const TENDER_RATE_CONDITION_LIST_ITEMS = TENDER_RATE_CONDITION_VALUES.map(value => ({ text: value, value }));

const TENDER_DIRECT_TS_VALUES = ["DIRECT", "T/S"];

const TENDER_DIRECT_TS_LIST_ITEMS = TENDER_DIRECT_TS_VALUES.map(value => ({ text: value, value }));

const DETAIL_BUTTON_COLUMN_NAME = "__ndgw_detail_button__";
const DETAIL_BUTTON_LABEL = "Detail";

const createDetailButtonColumn = (): OptColumn => ({
    name: DETAIL_BUTTON_COLUMN_NAME,
    header: DETAIL_BUTTON_LABEL,
    align: "center",
    width: 100,
    minWidth: 90,
    resizable: false,
    sortable: false,
    rowSpan: false,
    formatter: () => `<button type="button" class="ndgw-button ndgw-detail-button">${DETAIL_BUTTON_LABEL}</button>`
});

type EmployeeInfo = { EMPNO: string; EMP_NM: string; ACCTG_DEPT_NM: string };

const EMPLOYEE_FETCH_BATCH_SIZE = 100;

function extractArrayFromPayload<T>(payload: unknown): T[] {
    if (Array.isArray(payload)) {
        return payload as T[];
    }
    if (payload && typeof payload === "object") {
        const dataProperty = (payload as { data?: unknown; items?: unknown }).data;
        const itemsProperty = (payload as { items?: unknown }).items;
        if (Array.isArray(dataProperty)) {
            return dataProperty as T[];
        }
        if (Array.isArray(itemsProperty)) {
            return itemsProperty as T[];
        }
    }
    return [];
}

function pickFirstString(...candidates: Array<string | undefined | null>): string | undefined {
    for (const candidate of candidates) {
        if (typeof candidate === "string") {
            const trimmed = candidate.trim();
            if (trimmed.length > 0) {
                return trimmed;
            }
        }
    }
    return undefined;
}

function normalizeEmpNo(value: unknown): string {
    if (value === null || value === undefined) {
        return "";
    }
    return String(value).trim();
}

function chunkArray<T>(values: T[], chunkSize: number): T[][] {
    if (!Array.isArray(values) || !values.length) {
        return [];
    }
    const size = Number.isFinite(chunkSize) && chunkSize > 0 ? Math.trunc(chunkSize) : values.length;
    if (size <= 0) {
        return [values];
    }
    const chunks: T[][] = [];
    for (let index = 0; index < values.length; index += size) {
        chunks.push(values.slice(index, index + size));
    }
    return chunks;
}

type LaneIdInput = string | string[] | Set<string> | null | undefined;

interface CheckRowsByLaneIdsOptions {
    suppressAction?: boolean;
    clearExisting?: boolean;
}

interface CheckRowsByLaneIdsResult {
    requested: number;
    matched: number;
}

const normalizeLaneIdInput = (input: LaneIdInput): string[] => {
    if (input === null || input === undefined) {
        return [];
    }

    if (Array.isArray(input)) {
        const seen = new Set<string>();
        const normalized: string[] = [];
        input.forEach(value => {
            if (value === null || value === undefined) {
                return;
            }
            const trimmed = String(value)
                .trim()
                .replace(/^['"]+|['"]+$/g, "");
            if (!trimmed || seen.has(trimmed)) {
                return;
            }
            seen.add(trimmed);
            normalized.push(trimmed);
        });
        return normalized;
    }

    if (input instanceof Set) {
        return normalizeLaneIdInput(Array.from(input));
    }

    if (typeof input === "string") {
        const trimmed = input.trim();
        if (!trimmed) {
            return [];
        }

        let candidates: unknown[] = [];

        if (trimmed.startsWith("[") && trimmed.endsWith("]")) {
            try {
                const parsed = JSON.parse(trimmed);
                if (Array.isArray(parsed)) {
                    candidates = parsed;
                }
            } catch (error) {
                void error;
                /* Fall back to manual parsing */
            }
        }

        if (!candidates.length) {
            const sanitized = trimmed.replace(/^\[|\]$/g, "");
            candidates = sanitized.split(/[\s,;|]+/);
        }

        return normalizeLaneIdInput(candidates as string[]);
    }

    return normalizeLaneIdInput([String(input)]);
};

const cloneTreeAttributesForGrid = (tree: Record<string, any> | undefined): Record<string, any> | undefined => {
    if (!tree || typeof tree !== "object") {
        return undefined;
    }
    const clonedTree: Record<string, any> = { ...tree };
    if (Array.isArray(tree.childRowKeys)) {
        clonedTree.childRowKeys = [...tree.childRowKeys];
    }
    return clonedTree;
};

const cloneRowForGrid = (row: Record<string, any>): Record<string, any> => {
    const cloned: Record<string, any> = { ...row };
    delete cloned.rowKey;
    delete cloned.parentRowKey;
    delete (cloned as any).parentRowId;

    const originalAttributes = row?._attributes;
    if (originalAttributes && typeof originalAttributes === "object") {
        const clonedAttributes: Record<string, any> = { ...originalAttributes };

        if (originalAttributes.className && typeof originalAttributes.className === "object") {
            const clonedClassName: Record<string, any> = { ...originalAttributes.className };
            if (originalAttributes.className.column && typeof originalAttributes.className.column === "object") {
                clonedClassName.column = { ...originalAttributes.className.column };
            }
            clonedAttributes.className = clonedClassName;
        }

        if (originalAttributes.tree && typeof originalAttributes.tree === "object") {
            const clonedTree = cloneTreeAttributesForGrid(originalAttributes.tree);
            if (clonedTree) {
                clonedAttributes.tree = clonedTree;
            } else {
                delete clonedAttributes.tree;
            }
        }

        if (Object.prototype.hasOwnProperty.call(originalAttributes, "height")) {
            clonedAttributes.height = originalAttributes.height;
        }

        cloned._attributes = clonedAttributes;
    }

    if (Array.isArray(row?._children)) {
        cloned._children = row._children.map(child => cloneRowForGrid(child));
    } else if (Object.prototype.hasOwnProperty.call(cloned, "_children")) {
        delete (cloned as any)._children;
    }

    return cloned;
};

const extractParentUniqueRowValue = (row: Record<string, any> | null | undefined): string | null => {
    if (!row || typeof row !== "object") {
        return null;
    }
    const rawValue = (row as any)?.parentUniqueRowValue;
    if (rawValue === null || rawValue === undefined) {
        return null;
    }
    if (typeof rawValue === "string") {
        const trimmed = rawValue.trim();
        return trimmed.length ? trimmed : null;
    }
    if (typeof rawValue === "number" && Number.isFinite(rawValue)) {
        return String(rawValue);
    }
    return null;
};

const getTreeStateFromRow = (row: Record<string, any> | null | undefined): { hidden?: boolean } | undefined => {
    if (!row || typeof row !== "object") {
        return undefined;
    }
    const attributes = (row as any)?._attributes;
    if (!attributes || typeof attributes !== "object") {
        return undefined;
    }
    const treeState = attributes.tree;
    if (!treeState || typeof treeState !== "object") {
        return undefined;
    }
    return treeState as { hidden?: boolean };
};

interface CarrierSelectionPayload {
    rowId: string;
    columnCode: string;
    code: string;
    name: string;
}

const stripUnderscoreKeysDeep = (input: unknown): unknown => {
    return input;
};

const CPS_VALUE_TYPE_PREFIX = "CPS_CD_";
const CPS_ORIGINAL_MAP_KEY = "__ndgwCpsOriginal";

type CpsOriginalValueMap = Record<string, any>;

const extractListFromPayload = (payload: unknown): unknown[] => {
    if (Array.isArray(payload)) {
        return payload;
    }
    if (!isRecord(payload)) {
        return [];
    }
    if (Array.isArray((payload as Record<string, any>).data)) {
        return (payload as Record<string, any>).data;
    }
    if (Array.isArray((payload as Record<string, any>).items)) {
        return (payload as Record<string, any>).items;
    }
    if (Array.isArray((payload as Record<string, any>).results)) {
        return (payload as Record<string, any>).results;
    }
    return [];
};

const extractCpsCodeId = (valueType: string | null | undefined): string | null => {
    if (!valueType || typeof valueType !== "string") {
        return null;
    }
    if (!valueType.startsWith(CPS_VALUE_TYPE_PREFIX)) {
        return null;
    }

    const codeId = valueType.slice(CPS_VALUE_TYPE_PREFIX.length).trim();
    return codeId.length ? codeId : null;
};

const isCpsPickupValueType = (valueType: string | null | undefined): boolean => {
    if (!valueType || typeof valueType !== "string") {
        return false;
    }
    return valueType.toUpperCase() === "CPS_PICKUP";
};

const isRecord = (value: unknown): value is Record<string, any> => {
    return Boolean(value) && typeof value === "object" && !Array.isArray(value);
};

const parseColumnAlignment = (rawValue: string | null | undefined): GridColumn["alignment"] => {
    if (!rawValue || typeof rawValue !== "string") {
        return undefined;
    }

    const normalized = rawValue.split(".").pop()?.toLowerCase();

    if (normalized === "left" || normalized === "center" || normalized === "right") {
        return normalized;
    }

    return undefined;
};

const GRID_DATE_INPUT_PATTERN = /^\d{4}-\d{2}-\d{2}$/;

const formatDateForGridInput = (date: Date): string => {
    const year = date.getFullYear();
    const month = String(date.getMonth() + 1).padStart(2, "0");
    const day = String(date.getDate()).padStart(2, "0");
    return `${year}-${month}-${day}`;
};

const getTodayGridDateValue = (): string => {
    return formatDateForGridInput(new Date());
};

const isValidGridDateInput = (value: string): boolean => {
    if (!GRID_DATE_INPUT_PATTERN.test(value)) {
        return false;
    }

    const [yearString, monthString, dayString] = value.split("-");
    const year = Number(yearString);
    const month = Number(monthString);
    const day = Number(dayString);

    if (
        !Number.isInteger(year) ||
        !Number.isInteger(month) ||
        !Number.isInteger(day) ||
        month < 1 ||
        month > 12 ||
        day < 1 ||
        day > 31
    ) {
        return false;
    }

    const candidate = new Date(Date.UTC(year, month - 1, day));
    return (
        candidate.getUTCFullYear() === year && candidate.getUTCMonth() === month - 1 && candidate.getUTCDate() === day
    );
};

const normalizeGridDateValue = (rawValue: unknown): string => {
    if (rawValue instanceof Date) {
        return formatDateForGridInput(rawValue);
    }

    if (typeof rawValue === "string") {
        const trimmed = rawValue.trim();
        if (!trimmed) {
            return "";
        }

        if (isValidGridDateInput(trimmed)) {
            return trimmed;
        }

        const potentialIso = trimmed.length >= 10 ? trimmed.slice(0, 10) : "";
        if (potentialIso && isValidGridDateInput(potentialIso)) {
            return potentialIso;
        }

        return getTodayGridDateValue();
    }

    if (rawValue === null || rawValue === undefined) {
        return "";
    }

    return getTodayGridDateValue();
};

const GRID_INTEGER_INPUT_PATTERN = /^-?\d+$/;
const GRID_DECIMAL_INPUT_PATTERN = /^-?\d+(?:\.\d+)?$/;

const isEmptyCellValue = (value: unknown): boolean => value === null || value === undefined || value === "";

const normalizeValidationValue = (value: unknown): string => {
    if (value === null || value === undefined) {
        return "";
    }
    if (typeof value === "string") {
        return value.trim();
    }
    if (value instanceof Date) {
        return formatDateForGridInput(value);
    }
    return String(value);
};

const isValidIntegerValue = (value: unknown): boolean => {
    if (isEmptyCellValue(value)) {
        return true;
    }

    if (typeof value === "number") {
        return Number.isInteger(value);
    }

    if (typeof value === "string") {
        const normalized = value.trim();
        if (!normalized) {
            return true;
        }
        return GRID_INTEGER_INPUT_PATTERN.test(normalized);
    }

    return false;
};

const isValidDecimalValue = (value: unknown): boolean => {
    if (isEmptyCellValue(value)) {
        return true;
    }

    if (typeof value === "number") {
        return Number.isFinite(value);
    }

    if (typeof value === "string") {
        const normalized = value.trim();
        if (!normalized) {
            return true;
        }
        return GRID_DECIMAL_INPUT_PATTERN.test(normalized);
    }

    return false;
};

const isValidDateValue = (value: unknown): boolean => {
    if (isEmptyCellValue(value)) {
        return true;
    }

    if (value instanceof Date) {
        return isValidGridDateInput(formatDateForGridInput(value));
    }

    if (typeof value === "string") {
        const normalized = value.trim();
        if (!normalized) {
            return true;
        }
        return isValidGridDateInput(normalized);
    }

    return false;
};

const buildAllowedDropdownValues = (items: Array<{ value: any }>): Set<string> => {
    const allowed = new Set<string>();
    items.forEach(item => {
        if (!item) {
            return;
        }
        const normalized = normalizeValidationValue(item.value);
        if (!normalized && item.value !== "" && item.value !== 0) {
            return;
        }
        allowed.add(normalized);
    });
    return allowed;
};

const normalizeColumnCode = (code: unknown): string => {
    if (typeof code !== "string") {
        return "";
    }
    const trimmed = code.trim();
    return trimmed ? trimmed.toUpperCase() : "";
};

const getColumnInitialEditable = (column: GridColumn): boolean => {
    if (typeof column.initialEditable === "boolean") {
        return column.initialEditable;
    }
    return column.editable;
};

const TENDER_COLUMN_SPLIT_INDEX: Partial<Record<NewDataGridWidgetContainerProps["columnNameEnum"], number>> = {
    OCEAN: 32,
    OCEAN_SECOND_SECTION: 28,
    OCEAN_THIRD_SECTION: 32,
    AIR: 32,
    AIR_SECOND_SECTION: 28,
    AIR_THIRD_SECTION: 32,
    FTL_LTL: 26,
    RAIL: 55,
    EXPRESS: 8,
    LMD_INSTALLATION: 19,
    BULK: 32,
    BULK_SECOND_SECTION: 28,
    BULK_THIRD_SECTION: 32,
    LCL: 32,
    LCL_SECOND_SECTION: 28,
    LCL_THIRD_SECTION: 32,
    ETC: 28,
    RAIL_OCEAN: 67,
    RAIL_OCEAN_SECOND_SECTION: 28
};

const TENDER_V2_COLUMN_SPLIT_INDEX: Partial<Record<NewDataGridWidgetContainerProps["columnNameEnum"], number>> = {
    OCEAN: 39
};

const REQUEST_INFORMATION_GROUP_NAME = "Request Information";
const TARGET_PRICE_GROUP_NAME = "Target Price";
const TARGET_PRICE_CODE_SUFFIX = "TARPR";
const TENDER_V2_REQUEST_INFO_COLUMN_NAME = "OCEAN";
const TENDER_V2_TYPE_CODE = "TENDERV2";

const isRequestInformationGroup = (groupName: string | undefined): boolean => {
    if (typeof groupName !== "string") {
        return false;
    }
    return groupName.trim().toLowerCase() === REQUEST_INFORMATION_GROUP_NAME.toLowerCase();
};

const normalizeTenderV2TargetPriceColumns = (columns: GridColumn[]): GridColumn[] => {
    if (!columns.length) {
        return columns;
    }

    const sortedByOrder = [...columns].sort((a, b) => a.order - b.order);
    const requestInfoColumns: GridColumn[] = [];
    const targetPriceColumns: GridColumn[] = [];
    const otherColumns: GridColumn[] = [];

    sortedByOrder.forEach(column => {
        const normalizedCode = normalizeColumnCode(column.code);
        const isTargetPrice = normalizedCode.endsWith(TARGET_PRICE_CODE_SUFFIX);

        if (isTargetPrice) {
            targetPriceColumns.push({
                ...column,
                groupName: TARGET_PRICE_GROUP_NAME
            });
            return;
        }

        if (isRequestInformationGroup(column.groupName)) {
            requestInfoColumns.push(column);
            return;
        }

        otherColumns.push(column);
    });

    if (!targetPriceColumns.length) {
        return columns;
    }

    const reorderedColumns = [...requestInfoColumns, ...targetPriceColumns, ...otherColumns];

    return reorderedColumns.map((column, index) => ({
        ...column,
        order: index
    }));
};

const mapColumnObjectToGridColumn = (columnObj: any): GridColumn => {
    const visibilityValue = columnObj?.get?.("Visibility");
    const visibility = typeof visibilityValue === "boolean" ? visibilityValue : Boolean(visibilityValue);
    const orderValue = columnObj?.get?.("Order");
    const order =
        orderValue && typeof (orderValue as any).toNumber === "function"
            ? (orderValue as any).toNumber()
            : typeof orderValue === "number"
            ? orderValue
            : Number(orderValue) || 0;
    const valueType = (columnObj?.get?.("ValueType") as string) || "";
    const isTenderTeuColumn = valueType === TENDER_TEU_VALUE_TYPE;
    const editableValue = isTenderTeuColumn ? true : (columnObj?.get?.("Editable") as boolean) ?? true;

    return {
        order,
        title: columnObj?.get?.("Name") as string,
        code: columnObj?.get?.("Code") as string,
        visible: visibility,
        initiallyVisible: visibility,
        editable: editableValue,
        initialEditable: editableValue,
        valueType,
        groupName: (columnObj?.get?.("GroupName") as string) || "",
        alignment: parseColumnAlignment(columnObj?.get?.("Alignment") as string | null)
    };
};

const buildTenderImportColumns = (
    rawColumns: GridColumn[],
    columnName: NewDataGridWidgetContainerProps["columnNameEnum"],
    additionalColumns: GridColumn[] = []
): GridColumn[] => {
    const sortedColumns = [...rawColumns].sort((a, b) => a.order - b.order);
    const normalizedAdditionalColumns = additionalColumns
        .map(column => ({ ...column }))
        .sort((a, b) => a.order - b.order);
    const splitIndex = columnName ? TENDER_COLUMN_SPLIT_INDEX[columnName] ?? 10 : 10;
    const leftColumns = sortedColumns
        .slice(0, Math.min(splitIndex, sortedColumns.length))
        .map(column => ({ ...column }));

    const existingOptionColumnIndex = leftColumns.findIndex(column => column.code === "TENDER_OPTION");
    const optionColumn: GridColumn =
        existingOptionColumnIndex >= 0
            ? {
                  ...leftColumns[existingOptionColumnIndex],
                  title: "Option",
                  visible: true,
                  frozen: true,
                  alignment: "center"
              }
            : {
                  order: 0,
                  title: "Option",
                  code: "TENDER_OPTION",
                  visible: true,
                  editable: false,
                  initialEditable: false,
                  width: 120,
                  minWidth: 120,
                  alignment: "center",
                  frozen: true
              };

    const columnsWithoutOption = leftColumns.filter(column => column.code !== "TENDER_OPTION");
    const seenCodes = new Set<string>(["TENDER_OPTION"]);
    const filteredAdditionalColumns = normalizedAdditionalColumns.filter(column => {
        if (!column || typeof column !== "object" || typeof column.code !== "string") {
            return false;
        }

        if (seenCodes.has(column.code)) {
            return false;
        }

        seenCodes.add(column.code);
        return true;
    });
    const filteredColumnsWithoutOption = columnsWithoutOption.filter(column => {
        if (seenCodes.has(column.code)) {
            return false;
        }

        seenCodes.add(column.code);
        return true;
    });
    const orderedColumns = [optionColumn, ...filteredAdditionalColumns, ...filteredColumnsWithoutOption];

    return orderedColumns.map((column, index) => ({
        ...column,
        order: index,
        frozen: column.code === "TENDER_OPTION" ? true : column.frozen
    }));
};

const fetchTenderV2RequestInformationColumns = (): Promise<GridColumn[]> => {
    return new Promise((resolve, reject) => {
        const xpathGroup = `//ColumnManagement.ColumnGroup[( Name = '${TENDER_V2_REQUEST_INFO_COLUMN_NAME}' and TypeCode = '${TENDER_V2_TYPE_CODE}' )]`;

        window.mx.data.get({
            xpath: xpathGroup,
            filter: {
                sort: [["GroupId", "desc"]],
                offset: 0,
                amount: 1
            },
            callback: columnGroups => {
                if (!columnGroups.length) {
                    resolve([]);
                    return;
                }

                const groupGuid = columnGroups[0].getGuid();
                const xpathColumns = `//ColumnManagement.Column[( ColumnManagement.Column_ColumnGroup = ${groupGuid} )]`;

                window.mx.data.get({
                    xpath: xpathColumns,
                    callback: columnObjects => {
                        const mappedColumns = columnObjects.map(mapColumnObjectToGridColumn);
                        // const requestInfoColumns = mappedColumns.filter(
                        //     column => column.groupName === REQUEST_INFORMATION_GROUP_NAME
                        // );
                        resolve(mappedColumns);
                    },
                    error: error => {
                        reject(error);
                    }
                });
            },
            error: error => {
                reject(error);
            }
        });
    });
};

export const NewDataGridWidgetComponent = ({
    gridId: mendixGridId,
    showRowCheck,
    showRowNumber,
    onlyAllowOneSelection,
    columnNameEnum,
    columnTypeEnum,
    dataList,
    Data,
    UniqueRowValue,
    uniqueValue,
    DataId,
    gridHeight,
    excludedColumns,
    allowEditableColumnCodes,
    blockEditableColumnCodes,
    gridAutoHeight,
    isReadOnly,
    commentAction,
    onCheckedAction,
    checkedLaneIds,
    showDetailBtn,
    onDetailClick,
    onInputActions
}: NewDataGridWidgetContainerProps): ReactElement => {
    const progressIdRef = useRef<number | null>(null);
    const gridContainerRef = useRef<HTMLDivElement>(null);
    const gridRef = useRef<HTMLDivElement>(null);
    const leftGridRef = useRef<HTMLDivElement>(null);
    const rightGridRef = useRef<HTMLDivElement>(null);
    const gridInstancesRef = useRef<{ single: Grid | null; left: Grid | null; right: Grid | null }>({
        single: null,
        left: null,
        right: null
    });
    const autoHeightFrameRef = useRef<number | null>(null);
    const lastAutoHeightContextRef = useRef<{
        height: number;
        single: Grid | null;
        left: Grid | null;
        right: Grid | null;
    } | null>(null);
    const dataRef = useRef<Array<Record<string, any>>>([]);
    const cpsCodeCacheRef = useRef<Map<string, Map<string, string>>>(new Map());
    const locationCodeCacheRef = useRef<Map<string, string>>(new Map());
    const rowIdCounterRef = useRef<number>(0);
    const rowKeyIdMapRef = useRef<WeakMap<Grid, Map<number | string, string>>>(new WeakMap());
    const hiddenColumnCodesRef = useRef<Set<string>>(new Set());
    const blockedEditColumnCodesRef = useRef<Set<string>>(new Set());
    const allowedEditColumnCodesRef = useRef<Set<string>>(new Set());
    const allColumnsEditBlockedRef = useRef<boolean>(false);
    const renderRequestIdRef = useRef<number>(0);
    const adjustLaneHighlightStoreRef = useRef<Set<string> | null>(null); // @REMOVE 임시 코드
    const pendingEmployeeNosRef = useRef<Set<string>>(new Set());
    const externalGridHeightRef = useRef<number | null>(null);
    const splitSyncRef = useRef<{
        isSyncing: boolean;
        scrollLockKey: SplitSide | null;
        disposeCallbacks: Array<() => void>;
        lastFilterState: SyncedFilterState | null;
        lastSortState: SortState | null;
        lastVisibleRowIds: Set<string> | null;
    }>({
        isSyncing: false,
        scrollLockKey: null,
        disposeCallbacks: [],
        lastFilterState: null,
        lastSortState: null,
        lastVisibleRowIds: null
    });
    const tenderV2DefaultSortAppliedRef = useRef(false);
    const singleSelectionGuardRef = useRef<boolean>(false);
    const inlineRequiredHighlightsRef = useRef<Map<string, Set<string>>>(new Map());
    const [bizCodes, setBizCodes] = useState<Array<{ dtl_cd: string; dtl_cd_nm: string }>>([]);
    const [emps, setEmps] = useState<EmployeeInfo[]>([]);
    const [currencies, setCurrencies] = useState<string[]>([]);
    const gridId = mendixGridId && mendixGridId.status === ValueStatus.Available ? mendixGridId.value : "";
    const performanceLoggerRef = useRef<ConsolePerformanceLogger>(createConsolePerformanceLogger(gridId));
    const [loaded, setLoaded] = useState(false);
    const [columns, setColumns] = useState<GridColumn[]>([]);
    const isGridReadOnly = useMemo(() => {
        if (!isReadOnly || isReadOnly.status !== ValueStatus.Available) {
            return false;
        }
        return Boolean(isReadOnly.value);
    }, [isReadOnly?.status, isReadOnly?.value]);
    const [groupGuid, setGroupGuid] = useState<string>("");
    const [deleteGuids, setDeleteGuids] = useState<string[]>([]);
    const resolvedSplitIndex = useMemo(() => {
        if (!columnTypeEnum || !columnNameEnum) {
            return null;
        }

        if (columnTypeEnum === "TENDER") {
            if (columnNameEnum === "WAREHOUSE" || columnNameEnum === "LMD_INSTALLATION") {
                return null;
            }

            return TENDER_COLUMN_SPLIT_INDEX[columnNameEnum] ?? 10;
        }

        if (columnTypeEnum === "TENDERV2") {
            return TENDER_V2_COLUMN_SPLIT_INDEX[columnNameEnum] ?? 10;
        }

        return null;
    }, [columnNameEnum, columnTypeEnum]);
    const visibleColumnsForLayout = useMemo(
        () =>
            columns
                .filter(column => column.visible)
                .sort((a, b) => {
                    return a.order - b.order;
                }),
        [columns]
    );
    const sortedAllColumns = useMemo(
        () =>
            columns.length
                ? [...columns].sort((a, b) => {
                      return a.order - b.order;
                  })
                : [],
        [columns]
    );
    const leftColumnCodeSet = useMemo(() => {
        if (!sortedAllColumns.length) {
            return null;
        }

        if (columnTypeEnum === "TENDERV2") {
            const requestInfoCodes = sortedAllColumns
                .filter(column => isRequestInformationGroup(column.groupName))
                .map(column => column.code);

            if (requestInfoCodes.length) {
                return new Set(requestInfoCodes);
            }
        }

        if (typeof resolvedSplitIndex !== "number") {
            return null;
        }

        const slice = sortedAllColumns.slice(0, resolvedSplitIndex).map(column => column.code);
        return new Set(slice);
    }, [columnTypeEnum, resolvedSplitIndex, sortedAllColumns]);

    const splitPreview = useMemo(() => {
        if (!leftColumnCodeSet) {
            return {
                isSplit: false,
                left: visibleColumnsForLayout,
                right: [] as GridColumn[]
            };
        }

        const left: GridColumn[] = [];
        const right: GridColumn[] = [];

        visibleColumnsForLayout.forEach(column => {
            if (leftColumnCodeSet.has(column.code)) {
                left.push(column);
            } else {
                right.push(column);
            }
        });

        if (!left.length || !right.length) {
            return {
                isSplit: false,
                left: visibleColumnsForLayout,
                right: [] as GridColumn[]
            };
        }

        return {
            isSplit: true,
            left,
            right
        };
    }, [leftColumnCodeSet, visibleColumnsForLayout]);
    const shouldRenderSplitLayout = splitPreview.isSplit;
    const isSingleSelectionEnabled = onlyAllowOneSelection === "yes";
    const checkedActionSuppressionRef = useRef(0);
    const onInputActionSuppressionRef = useRef<Set<string>>(new Set());

    const markOnInputActionSuppressed = (rowKey: number | string, columnName: string) => {
        onInputActionSuppressionRef.current.add(`${rowKey}::${columnName}`);
    };

    const consumeOnInputActionSuppression = (rowKey: number | string, columnName: string) => {
        const key = `${rowKey}::${columnName}`;
        const suppressed = onInputActionSuppressionRef.current.has(key);
        if (suppressed) {
            onInputActionSuppressionRef.current.delete(key);
        }
        return suppressed;
    };

    const executeCheckedAction = useCallback(() => {
        if (!onCheckedAction || checkedActionSuppressionRef.current > 0) {
            return;
        }
        if (onCheckedAction.canExecute) {
            onCheckedAction.execute();
        }
    }, [onCheckedAction]);
    const oppOwnerColumnCodes = useMemo(
        () => columns.filter(column => column.valueType === "OPP_OWNER").map(column => column.code),
        [columns]
    );
    const oppOwnerTeamColumnCodes = useMemo(
        () => columns.filter(column => column.valueType === "OPP_OWNER_TEAM").map(column => column.code),
        [columns]
    );
    const carrierNameColumnCodes = useMemo(
        () => columns.filter(column => column.valueType === "CARRIER_NAME").map(column => column.code),
        [columns]
    );
    const tenderTeuColumnCodes = useMemo(
        () => columns.filter(column => column.valueType === TENDER_TEU_VALUE_TYPE).map(column => column.code),
        [columns]
    );
    const tenderTeuContainerTypeColumnCodes = useMemo(() => {
        const normalizedTypeCode = normalizeColumnCode(RFQ_CONTAINER_TYPE_COLUMN_CODE);
        return columns
            .filter(
                column =>
                    column.valueType === "TENDER_CNTR_TYPE" || normalizeColumnCode(column.code) === normalizedTypeCode
            )
            .map(column => column.code);
    }, [columns]);
    const tenderTeuQuantityColumnCodes = useMemo(() => {
        const normalizedQuantityCode = normalizeColumnCode(RFQ_CONTAINER_QUANTITY_COLUMN_CODE);
        return columns
            .filter(column => normalizeColumnCode(column.code) === normalizedQuantityCode)
            .map(column => column.code);
    }, [columns]);
    const tenderTeuDependencyColumnCodes = useMemo(
        () =>
            new Set(
                [
                    RFQ_CONTAINER_TYPE_COLUMN_CODE,
                    RFQ_CONTAINER_QUANTITY_COLUMN_CODE,
                    ...tenderTeuContainerTypeColumnCodes,
                    ...tenderTeuQuantityColumnCodes
                ].map(normalizeColumnCode)
            ),
        [tenderTeuContainerTypeColumnCodes, tenderTeuQuantityColumnCodes]
    );
    const shouldDefaultCarrierCode = useMemo(() => {
        const carrierColumn = columns.find(column => column.code === CARRIER_CODE_COLUMN_CODE);
        if (!carrierColumn) {
            return false;
        }
        const { title } = carrierColumn;
        return typeof title === "string" && !title.includes("*");
    }, [columns]);

    const resolvedGridHeight = useMemo(() => {
        if (!gridHeight || gridHeight.status !== ValueStatus.Available) {
            return undefined;
        }
        const raw = gridHeight.value;
        if (typeof raw !== "string") {
            return undefined;
        }
        const trimmed = raw.trim();
        if (!trimmed) {
            return undefined;
        }
        const parsed = parseInt(trimmed, 10);
        if (!Number.isFinite(parsed) || parsed <= 0) {
            return undefined;
        }
        return parsed;
    }, [gridHeight]);

    const excludedColumnCodes = useMemo(() => {
        const codes = new Set<string>();
        if (!excludedColumns || excludedColumns.status !== ValueStatus.Available) {
            return codes;
        }
        const rawValue = excludedColumns.value;
        if (typeof rawValue !== "string") {
            return codes;
        }
        rawValue
            .split(/[,\n\r;]+/)
            .map(code => code.trim())
            .filter(Boolean)
            .forEach(code => codes.add(code.toUpperCase()));
        return codes;
    }, [excludedColumns?.status, excludedColumns?.value]);

    const allowedEditableColumnCodes = useMemo(() => {
        const codes = new Set<string>();
        if (!allowEditableColumnCodes || allowEditableColumnCodes.status !== ValueStatus.Available) {
            return codes;
        }
        const rawValue = allowEditableColumnCodes.value;
        if (typeof rawValue !== "string") {
            return codes;
        }
        rawValue
            .split(/[,\n\r;]+/)
            .map(code => normalizeColumnCode(code))
            .filter(Boolean)
            .forEach(code => codes.add(code));
        return codes;
    }, [allowEditableColumnCodes?.status, allowEditableColumnCodes?.value]);

    const blockedEditableColumnCodes = useMemo(() => {
        const codes = new Set<string>();
        if (!blockEditableColumnCodes || blockEditableColumnCodes.status !== ValueStatus.Available) {
            return codes;
        }
        const rawValue = blockEditableColumnCodes.value;
        if (typeof rawValue !== "string") {
            return codes;
        }
        rawValue
            .split(/[,\n\r;]+/)
            .map(code => normalizeColumnCode(code))
            .filter(Boolean)
            .forEach(code => codes.add(code));
        return codes;
    }, [blockEditableColumnCodes?.status, blockEditableColumnCodes?.value]);

    const hasAllowEditableColumnCodes = allowedEditableColumnCodes.size > 0;

    const normalizedCheckedLaneIds = useMemo(() => {
        if (!checkedLaneIds || checkedLaneIds.status !== ValueStatus.Available) {
            return [];
        }
        return normalizeLaneIdInput(checkedLaneIds.value ?? "");
    }, [checkedLaneIds?.status, checkedLaneIds?.value]);

    const shouldShowDetailButton = useMemo(() => {
        if (!showDetailBtn || showDetailBtn.status !== ValueStatus.Available) {
            return false;
        }
        return Boolean(showDetailBtn.value);
    }, [showDetailBtn?.status, showDetailBtn?.value]);

    const normalizedOnInputActions = useMemo(() => {
        const actionMap = new Map<string, { targetGridId: string }>();
        if (!Array.isArray(onInputActions)) {
            return actionMap;
        }

        onInputActions.forEach(actionConfig => {
            if (!actionConfig || typeof actionConfig !== "object") {
                return;
            }

            const columnCode = normalizeColumnCode((actionConfig as Record<string, any>).columnCode);
            const targetGridId = (actionConfig as Record<string, any>).targetGridId as string | undefined;

            if (columnCode && targetGridId) {
                actionMap.set(columnCode, { targetGridId });
            }
        });

        return actionMap;
    }, [onInputActions]);

    useEffect(() => {
        tenderV2DefaultSortAppliedRef.current = false;
    }, [columnTypeEnum]);

    useEffect(() => {}, [columns]);

    useEffect(() => {
        performanceLoggerRef.current = createConsolePerformanceLogger(gridId);
    }, [gridId]);

    const resolveEditableForColumn = useCallback(
        (column: GridColumn, initialEditable?: boolean): boolean => {
            if (isGridReadOnly) {
                return false;
            }

            const baseEditable =
                typeof initialEditable === "boolean" ? initialEditable : getColumnInitialEditable(column);
            const normalizedCode = normalizeColumnCode(column.code);

            if (allColumnsEditBlockedRef.current) {
                if (normalizedCode && allowedEditColumnCodesRef.current.has(normalizedCode)) {
                    return baseEditable;
                }
                return false;
            }

            if (!hasAllowEditableColumnCodes && normalizedCode && blockedEditableColumnCodes.has(normalizedCode)) {
                return false;
            }

            if (normalizedCode && blockedEditColumnCodesRef.current.has(normalizedCode)) {
                return false;
            }

            return baseEditable;
        },
        [blockedEditableColumnCodes, hasAllowEditableColumnCodes, isGridReadOnly]
    );

    const applyEditableOverridesToColumns = useCallback(() => {
        setColumns(prevColumns => {
            if (!prevColumns.length) {
                return prevColumns;
            }

            let didChange = false;

            const nextColumns = prevColumns.map(column => {
                const initialEditable = getColumnInitialEditable(column);
                const desiredEditable = resolveEditableForColumn(column, initialEditable);

                if (column.editable === desiredEditable && column.initialEditable === initialEditable) {
                    return column;
                }

                didChange = true;
                return {
                    ...column,
                    editable: desiredEditable,
                    initialEditable
                };
            });

            return didChange ? nextColumns : prevColumns;
        });
    }, [resolveEditableForColumn]);

    useEffect(() => {
        if (!allowedEditableColumnCodes.size) {
            if (allColumnsEditBlockedRef.current || allowedEditColumnCodesRef.current.size) {
                allColumnsEditBlockedRef.current = false;
                allowedEditColumnCodesRef.current.clear();
                applyEditableOverridesToColumns();
            }
            return;
        }

        allColumnsEditBlockedRef.current = true;
        allowedEditColumnCodesRef.current.clear();
        allowedEditableColumnCodes.forEach(code => {
            allowedEditColumnCodesRef.current.add(code);
        });
        applyEditableOverridesToColumns();
    }, [allowedEditableColumnCodes, applyEditableOverridesToColumns]);

    useEffect(() => {
        applyEditableOverridesToColumns();
    }, [applyEditableOverridesToColumns]);

    useEffect(() => {
        if (!columns.length) {
            return;
        }

        setColumns(prevColumns => {
            let didChange = false;

            const nextColumns = prevColumns.map(column => {
                const baseVisible = column.initiallyVisible ?? column.visible;
                const normalizedCode = column.code.trim().toUpperCase();
                const shouldHide = excludedColumnCodes.has(normalizedCode);
                const nextVisible = baseVisible && !shouldHide;

                if (column.initiallyVisible !== baseVisible || column.visible !== nextVisible) {
                    didChange = true;
                    return {
                        ...column,
                        initiallyVisible: baseVisible,
                        visible: nextVisible
                    };
                }

                return column;
            });

            return didChange ? nextColumns : prevColumns;
        });
    }, [columns, excludedColumnCodes]);

    const getActiveGrids = useCallback((): Grid[] => {
        const { single, left, right } = gridInstancesRef.current;
        if (single) {
            return [single];
        }
        const grids: Grid[] = [];
        if (left) {
            grids.push(left);
        }
        if (right) {
            grids.push(right);
        }
        return grids;
    }, []);

    const shouldApplyColumnToggle = useCallback(
        (targetGrid: Grid, columnCode: string): boolean => {
            const { single, left, right } = gridInstancesRef.current;

            if (!leftColumnCodeSet || targetGrid === single) {
                return true;
            }

            if (targetGrid === left) {
                return leftColumnCodeSet.has(columnCode);
            }

            if (targetGrid === right) {
                return !leftColumnCodeSet.has(columnCode);
            }

            return true;
        },
        [leftColumnCodeSet]
    );

    const updateTrackedColumnVisibility = useCallback((columnCodes: string[], shouldHide: boolean) => {
        if (!Array.isArray(columnCodes) || !columnCodes.length) {
            return;
        }

        const targetSet = hiddenColumnCodesRef.current;
        columnCodes.forEach(columnCode => {
            const normalized = normalizeColumnCode(columnCode);
            if (!normalized) {
                return;
            }
            if (shouldHide) {
                targetSet.add(normalized);
            } else {
                targetSet.delete(normalized);
            }
        });
    }, []);

    const applyHeightToContainers = useCallback(
        (height: number) => {
            if (!Number.isFinite(height) || height <= 0) {
                return;
            }

            const normalizedHeight = Math.max(height, 0);
            const rootElementId = gridId ? `pantos-grid-${gridId}` : null;

            if (rootElementId && typeof document !== "undefined") {
                const rootElement = document.getElementById(rootElementId);
                if (rootElement) {
                    rootElement.style.height = `${normalizedHeight}px`;
                }
            }

            if (gridRef.current) {
                gridRef.current.style.height = `${normalizedHeight}px`;
            }
            if (leftGridRef.current) {
                leftGridRef.current.style.height = `${normalizedHeight}px`;
            }
            if (rightGridRef.current) {
                rightGridRef.current.style.height = `${normalizedHeight}px`;
            }
        },
        [gridId]
    );

    const setGridHeight = useCallback(
        (rawHeight: number | string) => {
            let parsedHeight: number | null = null;

            if (typeof rawHeight === "number" && Number.isFinite(rawHeight)) {
                parsedHeight = rawHeight;
            } else if (typeof rawHeight === "string") {
                const trimmed = rawHeight.trim();
                if (trimmed.length) {
                    const numericHeight = Number.parseInt(trimmed, 10);
                    if (Number.isFinite(numericHeight)) {
                        parsedHeight = numericHeight;
                    }
                }
            }

            if (parsedHeight === null) {
                return;
            }

            if (parsedHeight <= 0) {
                return;
            }

            externalGridHeightRef.current = parsedHeight;

            const activeGrids = getActiveGrids();
            activeGrids.forEach(grid => {
                try {
                    grid.setHeight(parsedHeight);
                } catch (error) {
                    void error;
                }
            });

            applyHeightToContainers(parsedHeight);
        },
        [applyHeightToContainers, getActiveGrids]
    );
    const recomputeAutoHeight = useCallback(() => {
        if (gridAutoHeight !== "yes") {
            lastAutoHeightContextRef.current = null;
            return;
        }

        const container = gridContainerRef.current;
        if (!container) {
            return;
        }

        const rect = container.getBoundingClientRect();
        const containerHeight = rect?.height ?? container.clientHeight;

        if (!Number.isFinite(containerHeight) || containerHeight <= 0) {
            return;
        }

        const normalizedHeight = Math.max(containerHeight, 0);
        const { single, left, right } = gridInstancesRef.current;

        const nextContext = {
            height: normalizedHeight,
            single,
            left,
            right
        };

        const previous = lastAutoHeightContextRef.current;
        const isSameContext =
            previous &&
            Math.abs(previous.height - normalizedHeight) < 0.5 &&
            previous.single === nextContext.single &&
            previous.left === nextContext.left &&
            previous.right === nextContext.right;

        if (isSameContext) {
            return;
        }

        lastAutoHeightContextRef.current = nextContext;

        const activeGrids = getActiveGrids();

        if (activeGrids.length) {
            activeGrids.forEach(grid => {
                try {
                    grid.setHeight(normalizedHeight);
                    if (typeof (grid as any).refreshLayout === "function") {
                        (grid as any).refreshLayout();
                    }
                } catch (error) {
                    void error;
                }
            });
        }

        applyHeightToContainers(normalizedHeight);
    }, [applyHeightToContainers, getActiveGrids, gridAutoHeight]);
    const scheduleAutoHeightSync = useCallback(() => {
        if (gridAutoHeight !== "yes") {
            return;
        }

        if (autoHeightFrameRef.current !== null) {
            if (typeof window !== "undefined" && typeof window.cancelAnimationFrame === "function") {
                window.cancelAnimationFrame(autoHeightFrameRef.current);
            }
            autoHeightFrameRef.current = null;
        }

        const run = () => {
            autoHeightFrameRef.current = null;
            recomputeAutoHeight();
        };

        if (typeof window !== "undefined" && typeof window.requestAnimationFrame === "function") {
            autoHeightFrameRef.current = window.requestAnimationFrame(run);
        } else {
            run();
        }
    }, [gridAutoHeight, recomputeAutoHeight]);
    useEffect(() => {
        return () => {
            if (autoHeightFrameRef.current !== null) {
                if (typeof window !== "undefined" && typeof window.cancelAnimationFrame === "function") {
                    window.cancelAnimationFrame(autoHeightFrameRef.current);
                }
                autoHeightFrameRef.current = null;
            }
        };
    }, []);
    useEffect(() => {
        if (gridAutoHeight !== "yes") {
            lastAutoHeightContextRef.current = null;
            if (autoHeightFrameRef.current !== null) {
                if (typeof window !== "undefined" && typeof window.cancelAnimationFrame === "function") {
                    window.cancelAnimationFrame(autoHeightFrameRef.current);
                }
                autoHeightFrameRef.current = null;
            }
            return;
        }

        scheduleAutoHeightSync();

        const container = gridContainerRef.current;
        if (!container) {
            return;
        }

        if (typeof ResizeObserver === "undefined") {
            if (typeof window === "undefined") {
                return;
            }

            const handleResize = () => {
                scheduleAutoHeightSync();
            };

            window.addEventListener("resize", handleResize);

            return () => {
                window.removeEventListener("resize", handleResize);
            };
        }

        const observer = new ResizeObserver(() => {
            scheduleAutoHeightSync();
        });

        observer.observe(container);

        return () => {
            observer.disconnect();
        };
    }, [gridAutoHeight, scheduleAutoHeightSync]);

    const enforceSingleSelection = useCallback(
        (source: Grid, rawRowKey: number | string | null | undefined) => {
            if (!isSingleSelectionEnabled) {
                return;
            }

            if (!source) {
                return;
            }

            if (singleSelectionGuardRef.current) {
                return;
            }

            const activeGrids = getActiveGrids();
            if (!activeGrids.length) {
                return;
            }

            const sourceAny = source as any;
            const rowCount = typeof sourceAny.getRowCount === "function" ? sourceAny.getRowCount() : 0;

            if (rowCount <= 0) {
                // Nothing to select but make sure all grids are unchecked.
                singleSelectionGuardRef.current = true;
                const previousSyncing = splitSyncRef.current.isSyncing;
                splitSyncRef.current.isSyncing = true;
                try {
                    activeGrids.forEach(instance => {
                        const gridAny = instance as any;
                        if (typeof gridAny.uncheckAll === "function") {
                            gridAny.uncheckAll();
                        }
                    });
                } finally {
                    splitSyncRef.current.isSyncing = previousSyncing;
                    singleSelectionGuardRef.current = false;
                }
                return;
            }

            let rowIndex: number;
            if (rawRowKey === undefined || rawRowKey === null) {
                rowIndex = 0;
            } else {
                rowIndex = source.getIndexOfRow(rawRowKey);
                if (rowIndex < 0) {
                    rowIndex = 0;
                }
            }

            rowIndex = Math.max(0, Math.min(rowIndex, rowCount - 1));

            singleSelectionGuardRef.current = true;
            const previousSyncing = splitSyncRef.current.isSyncing;
            splitSyncRef.current.isSyncing = true;

            try {
                activeGrids.forEach(instance => {
                    const gridAny = instance as any;
                    if (typeof gridAny.uncheckAll === "function") {
                        gridAny.uncheckAll();
                    }
                });

                activeGrids.forEach(instance => {
                    const targetRow = instance.getRowAt(rowIndex);
                    if (!targetRow) {
                        return;
                    }
                    const gridAny = instance as any;
                    if (typeof gridAny.check === "function") {
                        gridAny.check(targetRow.rowKey);
                    }
                });
            } finally {
                splitSyncRef.current.isSyncing = previousSyncing;
                singleSelectionGuardRef.current = false;
            }
        },
        [getActiveGrids, isSingleSelectionEnabled, splitSyncRef]
    );

    const findRowInfoInInstance = useCallback(
        (instance: Grid | null, rowId: string): { row: Record<string, any>; rowKey: number | string } | null => {
            if (!instance || !rowId) {
                return null;
            }

            const gridAny = instance as any;

            const keyMap = rowKeyIdMapRef.current.get(instance);
            if (keyMap && keyMap.size) {
                for (const [rowKey, mappedId] of keyMap.entries()) {
                    if (mappedId === rowId) {
                        const row = gridAny.getRow ? (gridAny.getRow(rowKey) as Record<string, any> | null) : null;
                        if (row) {
                            return { row, rowKey };
                        }
                    }
                }
            }

            if (typeof gridAny.findRows === "function") {
                const matchedRows: Array<Record<string, any>> = gridAny.findRows(
                    (row: Record<string, any>) => row?.[ROW_ID_KEY] === rowId
                );
                if (matchedRows?.length) {
                    const candidate = matchedRows[0];
                    const rowKey = (candidate as any)?.rowKey;
                    if (rowKey !== undefined && rowKey !== null) {
                        return { row: candidate, rowKey };
                    }
                }
            }

            if (typeof gridAny.getRowCount === "function" && typeof gridAny.getRowAt === "function") {
                const count = gridAny.getRowCount();
                for (let index = 0; index < count; index += 1) {
                    const candidate = gridAny.getRowAt(index) as Record<string, any> | null;
                    if (candidate && candidate[ROW_ID_KEY] === rowId) {
                        const rowKey = (candidate as any)?.rowKey;
                        if (rowKey !== undefined && rowKey !== null) {
                            return { row: candidate, rowKey };
                        }
                    }
                }
            }

            if (typeof gridAny.getData === "function") {
                const data: Array<Record<string, any>> = gridAny.getData();
                for (const candidate of data) {
                    if (candidate && candidate[ROW_ID_KEY] === rowId) {
                        const rowKey = (candidate as any)?.rowKey;
                        if (rowKey !== undefined && rowKey !== null) {
                            return { row: candidate, rowKey };
                        }
                    }
                }
            }

            return null;
        },
        []
    );

    const checkRowByLaneId = useCallback((laneId: string): boolean => {
        const [normalizedLaneId] = normalizeLaneIdInput(laneId);
        if (!normalizedLaneId || !dataRef.current.length) {
            return false;
        }

        return dataRef.current.some(row => {
            const laneValue = row?.[RFQ_LANE_COLUMN_CODE];
            const rowLaneId = laneValue === null || laneValue === undefined ? "" : String(laneValue).trim();
            return rowLaneId === normalizedLaneId;
        });
    }, []);

    const checkRowsByLaneIds = useCallback(
        (laneIdInput: LaneIdInput, options?: CheckRowsByLaneIdsOptions): CheckRowsByLaneIdsResult => {
            const normalizedLaneIds = normalizeLaneIdInput(laneIdInput);
            const result: CheckRowsByLaneIdsResult = {
                requested: normalizedLaneIds.length,
                matched: 0
            };

            const activeGrids = getActiveGrids();
            if (!activeGrids.length) {
                return result;
            }

            if (!normalizedLaneIds.length) {
                if (options?.clearExisting) {
                    const previousSyncing = splitSyncRef.current.isSyncing;
                    splitSyncRef.current.isSyncing = true;
                    const previousSingleSelectionState = singleSelectionGuardRef.current;
                    singleSelectionGuardRef.current = true;
                    const shouldSuppress = options?.suppressAction === true;
                    if (shouldSuppress) {
                        checkedActionSuppressionRef.current += 1;
                    }
                    try {
                        activeGrids.forEach(instance => {
                            const gridAny = instance as any;
                            if (typeof gridAny.uncheckAll === "function") {
                                try {
                                    gridAny.uncheckAll();
                                } catch (error) {
                                    void error;
                                    /* no-op */
                                }
                            }
                        });
                    } finally {
                        splitSyncRef.current.isSyncing = previousSyncing;
                        singleSelectionGuardRef.current = previousSingleSelectionState;
                        if (shouldSuppress) {
                            checkedActionSuppressionRef.current = Math.max(0, checkedActionSuppressionRef.current - 1);
                        }
                    }
                }
                return result;
            }

            const laneIdToRowId = new Map<string, string>();
            dataRef.current.forEach(row => {
                const laneValue = row?.[RFQ_LANE_COLUMN_CODE];
                const laneIdValue = laneValue === null || laneValue === undefined ? "" : String(laneValue).trim();
                const rowIdValue = typeof row?.[ROW_ID_KEY] === "string" ? (row[ROW_ID_KEY] as string).trim() : "";
                if (!laneIdValue || !rowIdValue) {
                    return;
                }
                laneIdToRowId.set(laneIdValue, rowIdValue);
            });

            const rowIdsToCheck = normalizedLaneIds
                .map(laneId => laneIdToRowId.get(laneId))
                .filter((rowId): rowId is string => typeof rowId === "string" && rowId.length > 0);

            if (!rowIdsToCheck.length) {
                return result;
            }

            const previousSyncing = splitSyncRef.current.isSyncing;
            const previousSingleSelectionState = singleSelectionGuardRef.current;
            splitSyncRef.current.isSyncing = true;
            singleSelectionGuardRef.current = true;

            const shouldSuppress = options?.suppressAction === true;
            if (shouldSuppress) {
                checkedActionSuppressionRef.current += 1;
            }

            try {
                if (options?.clearExisting !== false) {
                    activeGrids.forEach(instance => {
                        const gridAny = instance as any;
                        if (typeof gridAny.uncheckAll === "function") {
                            try {
                                gridAny.uncheckAll();
                            } catch (error) {
                                void error;
                                /* no-op */
                            }
                        }
                    });
                }

                rowIdsToCheck.forEach(rowId => {
                    let rowApplied = false;
                    activeGrids.forEach(instance => {
                        const gridAny = instance as any;
                        const rowInfo = findRowInfoInInstance(instance, rowId);
                        if (!rowInfo || typeof gridAny.check !== "function") {
                            return;
                        }
                        try {
                            gridAny.check(rowInfo.rowKey);
                            rowApplied = true;
                        } catch (error) {
                            void error;
                            /* no-op */
                        }
                    });
                    if (rowApplied) {
                        result.matched += 1;
                    }
                });
            } finally {
                splitSyncRef.current.isSyncing = previousSyncing;
                singleSelectionGuardRef.current = previousSingleSelectionState;
                if (shouldSuppress) {
                    checkedActionSuppressionRef.current = Math.max(0, checkedActionSuppressionRef.current - 1);
                }
            }

            return result;
        },
        [findRowInfoInInstance, getActiveGrids]
    );

    useEffect(() => {
        if (!normalizedCheckedLaneIds.length) {
            return;
        }
        const activeGrids = getActiveGrids();
        if (!activeGrids.length) {
            return;
        }
        checkRowsByLaneIds(normalizedCheckedLaneIds, { suppressAction: true });
    }, [normalizedCheckedLaneIds, getActiveGrids, checkRowsByLaneIds]);

    const clearInlineValidationHighlights = useCallback(() => {
        if (!inlineRequiredHighlightsRef.current.size) {
            return;
        }

        const grids = getActiveGrids();
        if (!grids.length) {
            inlineRequiredHighlightsRef.current.clear();
            return;
        }

        const columnLookup = new Map<Grid, Set<string>>();
        grids.forEach(instance => {
            if (!instance) {
                return;
            }
            const rawColumns = typeof (instance as any).getColumns === "function" ? (instance as any).getColumns() : [];
            const columnSet = new Set<string>();
            rawColumns.forEach((column: any) => {
                if (column?.name) {
                    columnSet.add(column.name);
                }
            });
            columnLookup.set(instance, columnSet);
        });

        inlineRequiredHighlightsRef.current.forEach((columnCodes, rowId) => {
            columnCodes.forEach(columnCode => {
                grids.forEach(instance => {
                    if (!instance) {
                        return;
                    }
                    const columnSet = columnLookup.get(instance);
                    if (!columnSet || !columnSet.has(columnCode)) {
                        return;
                    }
                    const rowInfo = findRowInfoInInstance(instance, rowId);
                    if (!rowInfo) {
                        return;
                    }
                    if (typeof (instance as any).removeCellClassName === "function") {
                        try {
                            (instance as any).removeCellClassName(rowInfo.rowKey, columnCode, VALIDATION_ERROR_CLASS);
                        } catch (error) {
                            void error;
                            /* no-op */
                        }
                    }
                });
            });
        });

        inlineRequiredHighlightsRef.current.clear();
    }, [findRowInfoInInstance, getActiveGrids]);

    const handleCarrierSelection = useCallback(
        ({ rowId, columnCode, code, name }: CarrierSelectionPayload) => {
            if (!rowId) {
                return;
            }

            const targetRow = dataRef.current.find(row => row[ROW_ID_KEY] === rowId);
            if (targetRow) {
                targetRow[columnCode] = code;
                carrierNameColumnCodes.forEach(nameCode => {
                    targetRow[nameCode] = name;
                });
            }

            if (!carrierNameColumnCodes.length) {
                return;
            }

            const grids = getActiveGrids();
            if (!grids.length) {
                return;
            }

            grids.forEach(instance => {
                if (!instance) {
                    return;
                }

                const rowInfo = findRowInfoInInstance(instance, rowId);
                if (!rowInfo) {
                    return;
                }

                const columnInfos =
                    typeof (instance as any).getColumns === "function" ? (instance as any).getColumns() : [];
                const columnNames = new Set(columnInfos.map((column: any) => column.name));

                carrierNameColumnCodes.forEach(nameCode => {
                    if (!columnNames.has(nameCode)) {
                        return;
                    }

                    try {
                        instance.setValue(rowInfo.rowKey, nameCode, name, false);
                    } catch (error) {
                        void error;
                        /* no-op */
                    }
                });
            });
        },
        [carrierNameColumnCodes, findRowInfoInInstance, getActiveGrids]
    );
    const handleCarrierNameValueSelection = useCallback(
        ({ rowId, columnCode, name }: CarrierSelectionPayload) => {
            if (!rowId || !columnCode) {
                return;
            }

            const normalizedName = typeof name === "string" ? name : "";
            const targetRow = dataRef.current.find(row => row[ROW_ID_KEY] === rowId);
            if (targetRow) {
                targetRow[columnCode] = normalizedName;
            }

            const grids = getActiveGrids();
            if (!grids.length) {
                return;
            }

            grids.forEach(instance => {
                if (!instance) {
                    return;
                }

                const rowInfo = findRowInfoInInstance(instance, rowId);
                if (!rowInfo) {
                    return;
                }

                try {
                    instance.setValue(rowInfo.rowKey, columnCode, normalizedName, false);
                } catch (error) {
                    void error;
                    /* no-op */
                }
            });
        },
        [findRowInfoInInstance, getActiveGrids]
    );
    const empMap = useMemo(() => {
        const map = new Map<string, EmployeeInfo>();
        emps.forEach(emp => {
            const key = normalizeEmpNo(emp?.EMPNO);
            if (key) {
                map.set(key, emp);
            }
        });
        return map;
    }, [emps]);
    const computeOppOwnerTeamValue = useCallback(
        (row: Record<string, any>): string => {
            for (const code of oppOwnerColumnCodes) {
                const ownerValue = row?.[code];
                const normalized = normalizeEmpNo(ownerValue);
                if (!normalized) {
                    continue;
                }
                const emp = empMap.get(normalized);
                if (emp) {
                    return emp.ACCTG_DEPT_NM ?? "";
                }
            }
            return "";
        },
        [oppOwnerColumnCodes, empMap]
    );
    const applyOppOwnerTeamToRows = useCallback(
        (rows: Array<Record<string, any>>) => {
            const performanceLogger = performanceLoggerRef.current;
            return performanceLogger.measureSync(
                "rows.applyOppOwnerTeam",
                () => {
                    if (!Array.isArray(rows) || !rows.length || !oppOwnerTeamColumnCodes.length) {
                        return rows;
                    }
                    rows.forEach(row => {
                        const teamValue = computeOppOwnerTeamValue(row);
                        oppOwnerTeamColumnCodes.forEach(code => {
                            row[code] = teamValue;
                        });
                    });
                    return rows;
                },
                () => ({
                    rowCount: Array.isArray(rows) ? rows.length : 0,
                    targetColumnCount: oppOwnerTeamColumnCodes.length
                })
            );
        },
        [oppOwnerTeamColumnCodes, computeOppOwnerTeamValue]
    );

    const fetchEmployeesByEmpNos = useCallback((empNos: string[]): Promise<EmployeeInfo[]> => {
        const performanceLogger = performanceLoggerRef.current;
        let uniqueCount = 0;
        let batchCount = 0;
        return performanceLogger.measureAsync(
            "employees.fetchByEmpNos",
            async () => {
                if (!Array.isArray(empNos) || !empNos.length) {
                    return [];
                }

                const uniqueEmpNos = Array.from(
                    new Set(
                        empNos
                            .map(normalizeEmpNo)
                            .filter((value): value is string => typeof value === "string" && value.length > 0)
                    )
                );
                uniqueCount = uniqueEmpNos.length;

                if (!uniqueEmpNos.length) {
                    return [];
                }

                const batches = chunkArray(uniqueEmpNos, EMPLOYEE_FETCH_BATCH_SIZE);
                batchCount = batches.length;
                const aggregated: EmployeeInfo[] = [];

                for (const batch of batches) {
                    const params = new URLSearchParams();
                    params.set("empNos", batch.join(","));

                    let response: Response;
                    try {
                        response = await fetch(`/api/v1/employee?${params.toString()}`, {
                            method: "GET",
                            headers: {
                                Accept: "application/json"
                            },
                            credentials: "same-origin"
                        });
                    } catch (error) {
                        void error;
                        continue;
                    }

                    if (!response.ok) {
                        continue;
                    }

                    let payload: unknown;
                    try {
                        payload = await response.json();
                    } catch (error) {
                        void error;
                        continue;
                    }

                    const employees = extractArrayFromPayload<Record<string, string | undefined>>(payload)
                        .map(item => {
                            const EMPNO = pickFirstString(item.EMPNO, item.empNo, item.employeeNo, item.id);
                            const EMP_NM = pickFirstString(item.EMP_NM, item.empNm, item.name, item.fullName);
                            const ACCTG_DEPT_NM =
                                pickFirstString(item.ACCTG_DEPT_NM, item.acctgDeptNm, item.department, item.deptName) ??
                                "";

                            if (!EMPNO || !EMP_NM) {
                                return undefined;
                            }

                            return {
                                EMPNO,
                                EMP_NM,
                                ACCTG_DEPT_NM
                            };
                        })
                        .filter((item): item is EmployeeInfo => Boolean(item));

                    if (employees.length) {
                        aggregated.push(...employees);
                    }
                }

                return aggregated;
            },
            result => ({
                requestedEmpCount: uniqueCount,
                batchCount,
                fetchedCount: Array.isArray(result) ? result.length : 0
            })
        );
    }, []);

    const ensureEmployeesForRows = useCallback(
        async (rows: Array<Record<string, any>>) => {
            const performanceLogger = performanceLoggerRef.current;
            let discoveredCount = 0;
            let toFetchCount = 0;
            await performanceLogger.measureAsync(
                "employees.ensureForRows",
                async () => {
                    if (!Array.isArray(rows) || !rows.length) {
                        return;
                    }

                    if (!oppOwnerColumnCodes.length) {
                        return;
                    }

                    const discovered = new Set<string>();

                    const collectFromRow = (row: Record<string, any> | null | undefined) => {
                        if (!row || typeof row !== "object") {
                            return;
                        }

                        oppOwnerColumnCodes.forEach(code => {
                            const value = row[code];
                            const normalized = normalizeEmpNo(value);
                            if (normalized) {
                                discovered.add(normalized);
                            }
                        });

                        const children = (row as { _children?: Array<Record<string, any>> })?._children;
                        if (Array.isArray(children) && children.length) {
                            children.forEach(child => collectFromRow(child));
                        }
                    };

                    rows.forEach(row => collectFromRow(row));
                    discoveredCount = discovered.size;

                    if (!discovered.size) {
                        return;
                    }

                    const existingSet = new Set(emps.map(emp => emp.EMPNO));
                    const pendingSet = pendingEmployeeNosRef.current;

                    const toFetch = Array.from(discovered).filter(empNo => {
                        if (!empNo) {
                            return false;
                        }
                        if (existingSet.has(empNo)) {
                            return false;
                        }
                        if (pendingSet.has(empNo)) {
                            return false;
                        }
                        return true;
                    });
                    toFetchCount = toFetch.length;

                    if (!toFetch.length) {
                        return;
                    }

                    toFetch.forEach(empNo => pendingSet.add(empNo));

                    try {
                        const fetched = await fetchEmployeesByEmpNos(toFetch);
                        if (fetched.length) {
                            setEmps(prev => {
                                if (!Array.isArray(prev)) {
                                    return fetched;
                                }
                                const map = new Map<string, EmployeeInfo>();
                                let hasChange = false;

                                prev.forEach(emp => {
                                    if (emp?.EMPNO) {
                                        map.set(emp.EMPNO, emp);
                                    }
                                });

                                fetched.forEach(emp => {
                                    if (!emp?.EMPNO) {
                                        return;
                                    }
                                    const existing = map.get(emp.EMPNO);
                                    if (
                                        !existing ||
                                        existing.EMP_NM !== emp.EMP_NM ||
                                        existing.ACCTG_DEPT_NM !== emp.ACCTG_DEPT_NM
                                    ) {
                                        map.set(emp.EMPNO, emp);
                                        hasChange = true;
                                    }
                                });

                                return hasChange ? Array.from(map.values()) : prev;
                            });
                        }
                    } catch (error) {
                        void error;
                    } finally {
                        toFetch.forEach(empNo => pendingSet.delete(empNo));
                    }
                },
                () => ({
                    rowCount: Array.isArray(rows) ? rows.length : 0,
                    discoveredEmpCount: discoveredCount,
                    toFetchCount
                })
            );
        },
        [emps, fetchEmployeesByEmpNos, oppOwnerColumnCodes]
    );

    const generateRowId = useCallback((): string => {
        rowIdCounterRef.current += 1;
        const prefix = uniqueValue?.value ?? "row";
        return `${prefix}_${rowIdCounterRef.current}_${Date.now()}`;
    }, [uniqueValue]);

    const ensureRowIds = useCallback(
        (rows: Array<Record<string, any>>): Array<Record<string, any>> => {
            const performanceLogger = performanceLoggerRef.current;
            return performanceLogger.measureSync(
                "rows.ensureRowIds",
                () =>
                    rows.map(row => {
                        if (!row[ROW_ID_KEY]) {
                            row[ROW_ID_KEY] = generateRowId();
                        }
                        return row;
                    }),
                () => ({
                    rowCount: Array.isArray(rows) ? rows.length : 0
                })
            );
        },
        [generateRowId]
    );

    const stripInternalFields = useCallback((row: Record<string, any>) => {
        const cleanedRow = { ...row };
        delete cleanedRow[ROW_ID_KEY];
        delete cleanedRow.rowKey;
        delete cleanedRow._attributes;
        delete (cleanedRow as any)._children;
        delete (cleanedRow as any)._disabledPriority;
        delete cleanedRow._leaf;
        delete (cleanedRow as any)._relationListItemMap;
        delete (cleanedRow as any).rowSpanMap;
        delete (cleanedRow as any).sortKey;
        delete (cleanedRow as any).uniqueKey;
        delete (cleanedRow as any).__ndgwValidErrorList;
        delete cleanedRow[CPS_ORIGINAL_MAP_KEY];
        return cleanedRow;
    }, []);

    const sanitizeRowForExternal = useCallback(
        (row: Record<string, any>): Record<string, any> => {
            const originalSource = row[CPS_ORIGINAL_MAP_KEY];
            const rowKeyValue = (row as any)?.rowKey;
            const withoutInternals = stripInternalFields(row);
            if (isRecord(originalSource)) {
                Object.entries(originalSource as CpsOriginalValueMap).forEach(([columnCode, originalValue]) => {
                    if (columnCode) {
                        withoutInternals[columnCode] = originalValue;
                    }
                });
            }
            if (rowKeyValue !== undefined && rowKeyValue !== null) {
                withoutInternals.rowKey = rowKeyValue;
            }
            if (shouldDefaultCarrierCode) {
                const currentValue = withoutInternals[CARRIER_CODE_COLUMN_CODE];
                const isEmptyValue =
                    currentValue === null ||
                    currentValue === undefined ||
                    (typeof currentValue === "string" && currentValue.trim().length === 0);
                if (isEmptyValue) {
                    withoutInternals[CARRIER_CODE_COLUMN_CODE] = CARRIER_CODE_PLACEHOLDER;
                }
            }
            return withoutInternals;
        },
        [stripInternalFields, shouldDefaultCarrierCode]
    );

    const ensureCpsMappings = useCallback(async (codeId: string, values: string[]) => {
        const performanceLogger = performanceLoggerRef.current;
        let missingCount = 0;
        await performanceLogger.measureAsync(
            "cps.ensureMappings",
            async () => {
                if (!codeId || !values.length) {
                    return;
                }

                const cache = cpsCodeCacheRef.current;
                let mapping = cache.get(codeId);
                if (!mapping) {
                    mapping = new Map<string, string>();
                    cache.set(codeId, mapping);
                }

                const missingValues = values.filter(value => !mapping!.has(value));
                missingCount = missingValues.length;
                if (!missingValues.length) {
                    return;
                }

                const params = new URLSearchParams();
                params.append("codeId", codeId);
                params.append("values", missingValues.join(","));

                try {
                    const response = await fetch(`/api/v1/cps/code?${params.toString()}`, {
                        method: "GET",
                        headers: {
                            Accept: "application/json"
                        },
                        credentials: "same-origin"
                    });

                    if (!response.ok) {
                        throw new Error(`Request failed with status ${response.status}`);
                    }

                    const payload = await response.json();
                    const list = extractListFromPayload(payload);

                    list.forEach(item => {
                        if (!item || !isRecord(item)) {
                            return;
                        }

                        const rawCode = item.code ?? (item as Record<string, any>).Code;
                        if (rawCode === null || rawCode === undefined) {
                            return;
                        }

                        const normalizedCode = String(rawCode);
                        const rawValue =
                            item.value ?? (item as Record<string, any>).Value ?? item.name ?? item.label ?? item.text;
                        const normalizedValue = rawValue === null || rawValue === undefined ? "" : String(rawValue);

                        mapping!.set(normalizedCode, normalizedValue);
                    });
                } catch (error) {
                    void error;
                } finally {
                    missingValues.forEach(value => {
                        if (!mapping!.has(value)) {
                            mapping!.set(value, value);
                        }
                    });
                }
            },
            () => ({
                codeId,
                incomingValueCount: values.length,
                missingValueCount: missingCount
            })
        );
    }, []);

    const ensureLocationCodeMappings = useCallback(async (codes: string[]) => {
        const performanceLogger = performanceLoggerRef.current;
        let requestedCount = 0;
        await performanceLogger.measureAsync(
            "location.ensureMappings",
            async () => {
                if (!Array.isArray(codes) || !codes.length) {
                    return;
                }

                const cache = locationCodeCacheRef.current;
                const tasks: Array<Promise<void>> = [];
                const seen = new Set<string>();

                codes.forEach(rawCode => {
                    if (rawCode === null || rawCode === undefined) {
                        return;
                    }

                    const stringValue = String(rawCode);
                    const trimmed = stringValue.trim();
                    const key = trimmed.length ? trimmed : stringValue;

                    if (!key || cache.has(key) || seen.has(key)) {
                        return;
                    }

                    seen.add(key);

                    tasks.push(
                        (async () => {
                            let displayValue: string;
                            try {
                                const response = await fetch(`/api/v1/location_code?query=${encodeURIComponent(key)}`, {
                                    method: "GET",
                                    headers: {
                                        Accept: "application/json"
                                    },
                                    credentials: "same-origin"
                                });

                                if (!response.ok) {
                                    throw new Error(`Request failed with status ${response.status}`);
                                }

                                const payload = await response.json();
                                const list = extractListFromPayload(payload);
                                const first = list.find(item => isRecord(item)) as Record<string, any> | undefined;

                                if (first) {
                                    const resolvedCode =
                                        first.code ??
                                        first.Code ??
                                        first.value ??
                                        first.Value ??
                                        first.key ??
                                        first.Key ??
                                        key;
                                    const resolvedCaption =
                                        first.caption ??
                                        first.Caption ??
                                        first.name ??
                                        first.Name ??
                                        first.label ??
                                        first.Label ??
                                        first.description ??
                                        first.Description ??
                                        first.text ??
                                        first.Text ??
                                        "";

                                    const normalizedCode = String(resolvedCode ?? key).trim() || key;
                                    const normalizedCaption = String(resolvedCaption ?? "").trim();

                                    displayValue = normalizedCaption
                                        ? `${normalizedCode} - ${normalizedCaption}`
                                        : normalizedCode;
                                } else {
                                    displayValue = key;
                                }
                            } catch (error) {
                                void error;
                                displayValue = key;
                            }

                            cache.set(key, displayValue);
                        })()
                    );
                });

                requestedCount = tasks.length;

                if (tasks.length) {
                    await Promise.all(tasks);
                }
            },
            () => ({
                requestedCodeCount: Array.isArray(codes) ? codes.length : 0,
                fetchTaskCount: requestedCount
            })
        );
    }, []);

    const applyCpsCodeValues = useCallback(
        async (rows: Array<Record<string, any>>, sortedColumns: GridColumn[]) => {
            const performanceLogger = performanceLoggerRef.current;
            let cpsColumnCount = 0;
            let pickupColumnCount = 0;
            return performanceLogger.measureAsync(
                "rows.applyCpsCodeValues",
                async () => {
                    if (!Array.isArray(rows) || !rows.length) {
                        return rows;
                    }

                    const cpsColumns = sortedColumns
                        .map(column => {
                            const codeId = extractCpsCodeId(column.valueType);
                            return codeId ? { column, codeId } : null;
                        })
                        .filter((item): item is { column: GridColumn; codeId: string } => Boolean(item && item.codeId));

                    const cpsPickupColumns = sortedColumns.filter(column => isCpsPickupValueType(column.valueType));
                    cpsColumnCount = cpsColumns.length;
                    pickupColumnCount = cpsPickupColumns.length;

                    if (!cpsColumns.length && !cpsPickupColumns.length) {
                        return rows;
                    }

                    const valuesByCodeId = new Map<string, Set<string>>();
                    const pickupValues = new Set<string>();

                    performanceLogger.measureSync(
                        "rows.collectCpsValues",
                        () => {
                            rows.forEach(row => {
                                cpsColumns.forEach(({ column, codeId }) => {
                                    const originalSource = row[CPS_ORIGINAL_MAP_KEY];
                                    const originalMap: CpsOriginalValueMap | undefined = isRecord(originalSource)
                                        ? (originalSource as CpsOriginalValueMap)
                                        : undefined;
                                    const hasOriginal = originalMap
                                        ? Object.prototype.hasOwnProperty.call(originalMap, column.code)
                                        : false;
                                    const rawValue = hasOriginal ? originalMap![column.code] : row[column.code];

                                    if (rawValue === null || rawValue === undefined || rawValue === "") {
                                        return;
                                    }

                                    const normalized = String(rawValue);
                                    let valueSet = valuesByCodeId.get(codeId);
                                    if (!valueSet) {
                                        valueSet = new Set<string>();
                                        valuesByCodeId.set(codeId, valueSet);
                                    }
                                    valueSet.add(normalized);
                                });

                                cpsPickupColumns.forEach(column => {
                                    const originalSource = row[CPS_ORIGINAL_MAP_KEY];
                                    const originalMap: CpsOriginalValueMap | undefined = isRecord(originalSource)
                                        ? (originalSource as CpsOriginalValueMap)
                                        : undefined;
                                    const hasOriginal = originalMap
                                        ? Object.prototype.hasOwnProperty.call(originalMap, column.code)
                                        : false;
                                    const rawValue = hasOriginal ? originalMap![column.code] : row[column.code];

                                    if (rawValue === null || rawValue === undefined || rawValue === "") {
                                        return;
                                    }

                                    const stringValue = String(rawValue);
                                    const trimmed = stringValue.trim();
                                    const key = trimmed.length ? trimmed : stringValue;
                                    if (key) {
                                        pickupValues.add(key);
                                    }
                                });
                            });
                        },
                        () => ({
                            rowCount: rows.length,
                            cpsColumnCount,
                            pickupColumnCount
                        })
                    );

                    await performanceLogger.measureAsync(
                        "rows.ensureCpsLookups",
                        async () => {
                            if (valuesByCodeId.size) {
                                await Promise.all(
                                    Array.from(valuesByCodeId.entries()).map(([codeId, valueSet]) =>
                                        ensureCpsMappings(codeId, Array.from(valueSet))
                                    )
                                );
                            }

                            if (pickupValues.size) {
                                await ensureLocationCodeMappings(Array.from(pickupValues));
                            }
                        },
                        () => ({
                            cpsLookupCount: valuesByCodeId.size,
                            pickupLookupCount: pickupValues.size
                        })
                    );

                    const cache = cpsCodeCacheRef.current;
                    const pickupCache = locationCodeCacheRef.current;

                    return performanceLogger.measureSync(
                        "rows.applyCpsMappings",
                        () =>
                            rows.map(row => {
                                const rowCopy: Record<string, any> = { ...row };
                                const originalSource = row[CPS_ORIGINAL_MAP_KEY];
                                const originalMap: CpsOriginalValueMap = isRecord(originalSource)
                                    ? { ...originalSource }
                                    : {};
                                let hasOriginalValues = Object.keys(originalMap).length > 0;

                                cpsColumns.forEach(({ column, codeId }) => {
                                    const mapping = cache.get(codeId);
                                    const hasStoredOriginal = Object.prototype.hasOwnProperty.call(
                                        originalMap,
                                        column.code
                                    );
                                    const rawValue = hasStoredOriginal ? originalMap[column.code] : row[column.code];

                                    if (rawValue === null || rawValue === undefined || rawValue === "") {
                                        if (hasStoredOriginal) {
                                            delete originalMap[column.code];
                                            hasOriginalValues = true;
                                        }
                                        rowCopy[column.code] = rawValue;
                                        return;
                                    }

                                    const key = String(rawValue);
                                    const mappedValue = mapping?.get(key);

                                    originalMap[column.code] = rawValue;
                                    hasOriginalValues = true;

                                    if (mappedValue !== undefined && mappedValue !== null) {
                                        rowCopy[column.code] = mappedValue;
                                    } else {
                                        rowCopy[column.code] = rawValue;
                                    }
                                });

                                cpsPickupColumns.forEach(column => {
                                    const hasStoredOriginal = Object.prototype.hasOwnProperty.call(
                                        originalMap,
                                        column.code
                                    );
                                    const rawValue = hasStoredOriginal ? originalMap[column.code] : row[column.code];

                                    if (rawValue === null || rawValue === undefined || rawValue === "") {
                                        if (hasStoredOriginal) {
                                            delete originalMap[column.code];
                                            hasOriginalValues = true;
                                        }
                                        rowCopy[column.code] = rawValue;
                                        return;
                                    }

                                    const stringValue = String(rawValue);
                                    const trimmed = stringValue.trim();
                                    const key = trimmed.length ? trimmed : stringValue;

                                    originalMap[column.code] = rawValue;
                                    hasOriginalValues = true;

                                    const mappedValue = pickupCache.get(key);

                                    if (mappedValue !== undefined && mappedValue !== null) {
                                        rowCopy[column.code] = mappedValue;
                                    } else {
                                        rowCopy[column.code] = stringValue;
                                    }
                                });

                                if (hasOriginalValues && Object.keys(originalMap).length > 0) {
                                    rowCopy[CPS_ORIGINAL_MAP_KEY] = originalMap;
                                } else {
                                    delete rowCopy[CPS_ORIGINAL_MAP_KEY];
                                }

                                return rowCopy;
                            }),
                        () => ({
                            rowCount: rows.length,
                            cpsColumnCount,
                            pickupColumnCount
                        })
                    );
                },
                () => ({
                    rowCount: Array.isArray(rows) ? rows.length : 0,
                    cpsColumnCount,
                    pickupColumnCount
                })
            );
        },
        [ensureCpsMappings, ensureLocationCodeMappings]
    );

    const getCpsDisplayValue = useCallback(
        async (codeId: string, codeValue: string) => {
            if (!codeId || !codeValue) {
                return undefined;
            }

            await ensureCpsMappings(codeId, [codeValue]);
            const mapping = cpsCodeCacheRef.current.get(codeId);
            return mapping?.get(codeValue);
        },
        [ensureCpsMappings]
    );

    const getCpsPickupDisplayValue = useCallback(
        async (codeValue: string) => {
            if (codeValue === null || codeValue === undefined) {
                return undefined;
            }

            const stringValue = String(codeValue);
            const trimmed = stringValue.trim();
            const key = trimmed.length ? trimmed : stringValue;

            if (!key) {
                return undefined;
            }

            await ensureLocationCodeMappings([key]);
            return locationCodeCacheRef.current.get(key);
        },
        [ensureLocationCodeMappings]
    );

    const getAdjustLaneHighlightStore = useCallback((): Set<string> => {
        // @REMOVE 임시 코드
        if (adjustLaneHighlightStoreRef.current) {
            return adjustLaneHighlightStoreRef.current;
        }

        const initial = new Set<string>();
        if (typeof window !== "undefined") {
            try {
                const storedValue = window.localStorage?.getItem(ADJUST_LANE_STORAGE_KEY);
                if (storedValue) {
                    const parsed = JSON.parse(storedValue) as unknown;
                    if (Array.isArray(parsed)) {
                        parsed.forEach(item => {
                            if (typeof item === "string" && item.trim()) {
                                initial.add(item.trim());
                            }
                        });
                    }
                }
            } catch (error) {
                void error;
            }
        }

        adjustLaneHighlightStoreRef.current = initial;
        return initial;
    }, []);

    const persistAdjustLaneHighlightStore = useCallback((store: Set<string>) => {
        // @REMOVE 임시 코드
        if (typeof window === "undefined" || typeof window.localStorage === "undefined") {
            return;
        }
        try {
            const payload = JSON.stringify(Array.from(store));
            window.localStorage.setItem(ADJUST_LANE_STORAGE_KEY, payload);
        } catch (error) {
            void error;
        }
    }, []);

    const markAdjustLaneHighlightsSeen = useCallback(
        (laneIds: Iterable<string>) => {
            // @REMOVE 임시 코드
            if (!laneIds) {
                return;
            }
            const store = getAdjustLaneHighlightStore();
            let shouldPersist = false;
            for (const laneId of laneIds) {
                if (typeof laneId !== "string") {
                    continue;
                }
                const normalized = laneId.trim();
                if (!normalized || store.has(normalized)) {
                    continue;
                }
                store.add(normalized);
                shouldPersist = true;
            }
            if (shouldPersist) {
                persistAdjustLaneHighlightStore(store);
            }
        },
        [getAdjustLaneHighlightStore, persistAdjustLaneHighlightStore]
    );

    /**
     * SECTION - Highlight rows which need adjustment
     * @author Gyubin Lee
     * @description Highlight rows if `TENDER_ADJUST_CODE` column has 'Adjust' in it
     */
    const highlightAdjustNeededRows = useCallback(
        (rows: Array<Record<string, any>>) => {
            const performanceLogger = performanceLoggerRef.current;
            let highlightedRowCount = 0;
            return performanceLogger.measureSync(
                "rows.highlightAdjustNeededRows",
                () => {
                    if (!Array.isArray(rows) || !rows.length) {
                        return rows;
                    }

                    const seenLaneIds = getAdjustLaneHighlightStore(); // @REMOVE 임시 코드
                    const newlyHighlightedLaneIds = new Set<string>(); // @REMOVE 임시 코드

                    rows.map(row => {
                        if (!row._attributes) {
                            row._attributes = {};
                        }
                        const attributes = row._attributes;
                        if (!attributes.className) {
                            attributes.className = {};
                        }
                        if (!attributes.className.column) {
                            attributes.className.column = {};
                        }

                        const laneValue = row?.[RFQ_LANE_COLUMN_CODE]; // @REMOVE 임시 코드
                        const laneId = laneValue === null || laneValue === undefined ? "" : String(laneValue).trim(); // @REMOVE 임시 코드
                        const shouldHighlightRow =
                            row[TENDER_ADJUST_CODE] == "Adjust" && (!laneId || !seenLaneIds.has(laneId)); // @REMOVE 임시 코드

                        if (shouldHighlightRow) {
                            if (laneId) {
                                newlyHighlightedLaneIds.add(laneId); // @REMOVE 임시 코드
                            }
                            highlightedRowCount += 1;
                            Object.keys(row).forEach(col => {
                                if (attributes.className.column[col]) {
                                    attributes.className.column[col] = [
                                        ...attributes.className.column[col],
                                        ADJUST_NEEDED_CLASS
                                    ];
                                } else {
                                    attributes.className.column[col] = [ADJUST_NEEDED_CLASS];
                                }
                            });
                        }

                        return row;
                    });

                    if (newlyHighlightedLaneIds.size) {
                        markAdjustLaneHighlightsSeen(newlyHighlightedLaneIds); // @REMOVE 임시 코드
                    }

                    return rows;
                },
                () => ({
                    rowCount: Array.isArray(rows) ? rows.length : 0,
                    highlightedRowCount
                })
            );
        },
        [getAdjustLaneHighlightStore, markAdjustLaneHighlightsSeen]
    );

    const clearAdjustNeededHighlightForLane = useCallback(
        (laneValue: unknown) => {
            const targetLaneId = laneValue === null || laneValue === undefined ? "" : String(laneValue).trim();

            if (!targetLaneId || !dataRef.current.length) {
                return;
            }

            const affectedRows = new Map<string, Set<string>>();

            const clearForRow = (row: Record<string, any> | undefined | null) => {
                if (!row || typeof row !== "object") {
                    return;
                }

                const rowLaneValue = row?.[RFQ_LANE_COLUMN_CODE];
                const rowLaneId =
                    rowLaneValue === null || rowLaneValue === undefined ? "" : String(rowLaneValue).trim();

                if (rowLaneId === targetLaneId) {
                    const attributes = row._attributes;
                    if (attributes && typeof attributes === "object") {
                        const className = attributes.className;
                        if (className && typeof className === "object") {
                            const columnClassMap = className.column;
                            if (columnClassMap && typeof columnClassMap === "object") {
                                const removedColumns: string[] = [];

                                Object.keys(columnClassMap).forEach(columnName => {
                                    const classList = columnClassMap[columnName];
                                    if (!Array.isArray(classList)) {
                                        return;
                                    }
                                    const filtered = classList.filter(name => name !== ADJUST_NEEDED_CLASS);
                                    if (filtered.length === classList.length) {
                                        return;
                                    }
                                    removedColumns.push(columnName);
                                    if (filtered.length) {
                                        columnClassMap[columnName] = filtered;
                                    } else {
                                        delete columnClassMap[columnName];
                                    }
                                });

                                if (!Object.keys(columnClassMap).length) {
                                    delete className.column;
                                }
                                if (!Object.keys(className).length) {
                                    delete attributes.className;
                                }

                                if (removedColumns.length && typeof row[ROW_ID_KEY] === "string") {
                                    const rowIdValue = row[ROW_ID_KEY] as string;
                                    const existingColumns = affectedRows.get(rowIdValue);
                                    const targetColumns = existingColumns ?? new Set<string>();
                                    if (!existingColumns) {
                                        affectedRows.set(rowIdValue, targetColumns);
                                    }
                                    removedColumns.forEach(columnName => targetColumns.add(columnName));
                                }
                            }
                        }
                    }
                }

                const children = (row as { _children?: Array<Record<string, any>> })?._children;
                if (Array.isArray(children) && children.length) {
                    children.forEach(child => clearForRow(child));
                }
            };

            dataRef.current.forEach(row => clearForRow(row));

            if (!affectedRows.size) {
                return;
            }

            const grids = getActiveGrids();
            if (!grids.length) {
                return;
            }

            const columnLookup = new Map<Grid, Set<string>>();
            grids.forEach(instance => {
                if (!instance) {
                    return;
                }
                const rawColumns =
                    typeof (instance as any).getColumns === "function" ? (instance as any).getColumns() : [];
                const columnSet = new Set<string>();
                rawColumns.forEach((column: any) => {
                    if (column?.name) {
                        columnSet.add(column.name);
                    }
                });
                columnLookup.set(instance, columnSet);
            });

            affectedRows.forEach((columns, rowId) => {
                grids.forEach(instance => {
                    if (!instance || typeof (instance as any).removeCellClassName !== "function") {
                        return;
                    }
                    const columnSet = columnLookup.get(instance);
                    const rowInfo = findRowInfoInInstance(instance, rowId);
                    if (!rowInfo) {
                        return;
                    }
                    columns.forEach(columnName => {
                        if (columnSet && !columnSet.has(columnName)) {
                            return;
                        }
                        try {
                            (instance as any).removeCellClassName(rowInfo.rowKey, columnName, ADJUST_NEEDED_CLASS);
                        } catch (error) {
                            void error;
                            /* no-op */
                        }
                    });
                });
            });
        },
        [getActiveGrids, findRowInfoInInstance]
    );

    const highlightDuplicateLane = useCallback(
        (rows: Array<Record<string, any>>) => {
            if (columnTypeEnum !== "TENDERV2") {
                return rows;
            }

            const performanceLogger = performanceLoggerRef.current;
            let highlightedRowCount = 0;
            return performanceLogger.measureSync(
                "rows.highlightDuplicateLane",
                () => {
                    if (!Array.isArray(rows) || !rows.length) {
                        return rows;
                    }

                    rows.map(row => {
                        if (!row._attributes) {
                            row._attributes = {};
                        }
                        const attributes = row._attributes;
                        if (!attributes.className) {
                            attributes.className = {};
                        }
                        if (!attributes.className.column) {
                            attributes.className.column = {};
                        }

                        const duplicateRowCount = rows.filter(
                            searchRow => searchRow[RFQ_LANE_COLUMN_CODE] === row[RFQ_LANE_COLUMN_CODE]
                        ).length;

                        if (duplicateRowCount > 1) {
                            highlightedRowCount += 1;
                            Object.keys(row).forEach(col => {
                                if (attributes.className.column[col]) {
                                    attributes.className.column[col] = [
                                        ...attributes.className.column[col],
                                        "ndgw-row--duplicate"
                                    ];
                                } else {
                                    attributes.className.column[col] = ["ndgw-row--duplicate"];
                                }
                            });
                        }

                        return row;
                    });

                    return rows;
                },
                () => ({
                    rowCount: Array.isArray(rows) ? rows.length : 0,
                    highlightedRowCount
                })
            );
        },
        [columnTypeEnum]
    );

    const applyValidationErrorsToRows = useCallback((rows: Array<Record<string, any>>) => {
        const performanceLogger = performanceLoggerRef.current;
        let highlightedRowCount = 0;
        let highlightColumnCount = 0;
        return performanceLogger.measureSync(
            "rows.applyValidationErrors",
            () => {
                if (!Array.isArray(rows) || !rows.length) {
                    return rows;
                }

                const highlightTargets = new Map<string, Set<string>>();

                rows.forEach(row => {
                    const rawValue = row?.[VALID_ERRORS_PROPERTY];
                    if (rawValue === null || rawValue === undefined) {
                        return;
                    }

                    const tokens: string[] = Array.isArray(rawValue)
                        ? rawValue
                              .map(item => {
                                  if (typeof item === "string") {
                                      return item.trim();
                                  }
                                  if (item === null || item === undefined) {
                                      return "";
                                  }
                                  return String(item).trim();
                              })
                              .filter(token => token.length > 0)
                        : typeof rawValue === "string"
                        ? rawValue
                              .split(",")
                              .map(token => token.trim())
                              .filter(token => token.length > 0)
                        : [];

                    if (!tokens.length) {
                        delete row.__ndgwValidErrorList;
                        return;
                    }

                    tokens.forEach(token => {
                        const markerIndex = token.indexOf(VALID_ERROR_DELIMITER);
                        if (markerIndex <= 0) {
                            return;
                        }

                        const laneId = token.slice(0, markerIndex).trim();
                        const suffix = token.slice(markerIndex + VALID_ERROR_DELIMITER.length).trim();
                        if (!laneId || !suffix) {
                            return;
                        }

                        const columnCode = `RFQ_${suffix}`;
                        let columnSet = highlightTargets.get(laneId);
                        if (!columnSet) {
                            columnSet = new Set<string>();
                            highlightTargets.set(laneId, columnSet);
                        }
                        columnSet.add(columnCode);
                    });

                    // Keep the parsed list for potential future lookups.
                    row.__ndgwValidErrorList = tokens;
                });

                if (!highlightTargets.size) {
                    return rows;
                }

                rows.forEach(row => {
                    const laneRaw = row?.[RFQ_LANE_COLUMN_CODE];
                    if (laneRaw === null || laneRaw === undefined) {
                        return;
                    }

                    const laneId = String(laneRaw).trim();
                    if (!laneId) {
                        return;
                    }

                    const columnCodes = highlightTargets.get(laneId);
                    if (!columnCodes || !columnCodes.size) {
                        return;
                    }

                    highlightedRowCount += 1;
                    highlightColumnCount += columnCodes.size;

                    if (!row._attributes) {
                        row._attributes = {};
                    }
                    const attributes = row._attributes;
                    if (!attributes.className) {
                        attributes.className = {};
                    }
                    if (!attributes.className.column) {
                        attributes.className.column = {};
                    }

                    columnCodes.forEach(columnCode => {
                        const existing = attributes.className.column[columnCode];
                        if (Array.isArray(existing)) {
                            if (!existing.includes(VALIDATION_ERROR_CLASS)) {
                                attributes.className.column[columnCode] = [...existing, VALIDATION_ERROR_CLASS];
                            }
                        } else if (typeof existing === "string" && existing.length > 0) {
                            if (existing !== VALIDATION_ERROR_CLASS) {
                                attributes.className.column[columnCode] = [existing, VALIDATION_ERROR_CLASS];
                            }
                        } else {
                            attributes.className.column[columnCode] = [VALIDATION_ERROR_CLASS];
                        }
                    });
                });

                return rows;
            },
            () => ({
                rowCount: Array.isArray(rows) ? rows.length : 0,
                highlightedRowCount,
                highlightColumnCount
            })
        );
    }, []);

    const syncColumnValueAcrossGrids = useCallback(
        (rowId: string, columnCode: string, value: any) => {
            if (!rowId || !columnCode) {
                return;
            }

            const grids = getActiveGrids();
            if (!grids.length) {
                return;
            }

            grids.forEach(instance => {
                if (!instance) {
                    return;
                }

                const rowInfo = findRowInfoInInstance(instance, rowId);
                if (!rowInfo) {
                    return;
                }

                const columnInfos =
                    typeof (instance as any).getColumns === "function" ? (instance as any).getColumns() : [];
                const columnNames = new Set(columnInfos.map((column: any) => column.name));
                if (!columnNames.has(columnCode)) {
                    return;
                }

                try {
                    instance.setValue(rowInfo.rowKey, columnCode, value, true);
                } catch (error) {
                    void error;
                    /* no-op */
                }
            });
        },
        [findRowInfoInInstance, getActiveGrids]
    );

    const computeTenderTeuValue = useCallback(
        (row: Record<string, any> | undefined | null) => {
            if (!row) {
                return null;
            }

            const resolveValueFor = (codes: string[], fallbackCode: string) => {
                for (const code of codes) {
                    const value = row[code];
                    if (value !== undefined) {
                        return value;
                    }
                }
                return row[fallbackCode];
            };

            const containerTypeRaw = resolveValueFor(tenderTeuContainerTypeColumnCodes, RFQ_CONTAINER_TYPE_COLUMN_CODE);
            const quantityRaw = resolveValueFor(tenderTeuQuantityColumnCodes, RFQ_CONTAINER_QUANTITY_COLUMN_CODE);
            const hasContainer =
                containerTypeRaw !== null &&
                containerTypeRaw !== undefined &&
                String(containerTypeRaw).trim().length > 0;
            const hasQuantity =
                quantityRaw !== null &&
                quantityRaw !== undefined &&
                (typeof quantityRaw === "number"
                    ? Number.isFinite(quantityRaw)
                    : String(quantityRaw).trim().length > 0);

            if (!hasContainer || !hasQuantity) {
                return null;
            }

            const normalizedContainer = String(containerTypeRaw).trim().slice(0, 2).toUpperCase();

            if (normalizedContainer === "20") {
                if (typeof quantityRaw === "string") {
                    const trimmed = quantityRaw.trim();
                    return trimmed.length ? trimmed : quantityRaw;
                }
                return quantityRaw;
            }

            if (normalizedContainer === "40") {
                const numericQuantity =
                    typeof quantityRaw === "number" ? quantityRaw : Number(String(quantityRaw).replace(/,/g, ""));
                if (!Number.isFinite(numericQuantity)) {
                    return null;
                }
                const doubled = numericQuantity * 2;
                return typeof quantityRaw === "number" ? doubled : String(doubled);
            }

            return null;
        },
        [tenderTeuContainerTypeColumnCodes, tenderTeuQuantityColumnCodes]
    );

    const recomputeTenderTeuForRow = useCallback(
        (
            rowId: string | null | undefined,
            sourceRow: Record<string, any> | undefined,
            mirrors: Array<Record<string, any>> = []
        ) => {
            if (!tenderTeuColumnCodes.length || !sourceRow) {
                return;
            }
            const teuValue = computeTenderTeuValue(sourceRow);
            const targets = [sourceRow, ...mirrors];
            targets.forEach(target => {
                if (!target) {
                    return;
                }
                tenderTeuColumnCodes.forEach(code => {
                    target[code] = teuValue;
                });
            });

            if (rowId) {
                tenderTeuColumnCodes.forEach(code => {
                    syncColumnValueAcrossGrids(rowId, code, teuValue);
                });
            }
        },
        [computeTenderTeuValue, syncColumnValueAcrossGrids, tenderTeuColumnCodes]
    );

    const syncOppOwnerTeamColumns = useCallback(
        (rowId: string, value: string) => {
            if (!oppOwnerTeamColumnCodes.length) {
                return;
            }

            const grids = getActiveGrids();
            if (!grids.length) {
                return;
            }

            grids.forEach(instance => {
                if (!instance) {
                    return;
                }

                const rowInfo = findRowInfoInInstance(instance, rowId);
                if (!rowInfo) {
                    return;
                }

                const columnInfos =
                    typeof (instance as any).getColumns === "function" ? (instance as any).getColumns() : [];
                const columnNames = new Set(columnInfos.map((column: any) => column.name));

                oppOwnerTeamColumnCodes.forEach(code => {
                    if (!columnNames.has(code)) {
                        return;
                    }

                    try {
                        instance.setValue(rowInfo.rowKey, code, value, false);
                    } catch (error) {
                        void error;
                        /* no-op */
                    }
                });
            });
        },
        [findRowInfoInInstance, getActiveGrids, oppOwnerTeamColumnCodes]
    );

    useEffect(() => {
        if (!oppOwnerTeamColumnCodes.length || !dataRef.current.length) {
            return;
        }

        dataRef.current.forEach(row => {
            const teamValue = computeOppOwnerTeamValue(row);
            let updated = false;

            oppOwnerTeamColumnCodes.forEach(code => {
                if (row[code] !== teamValue) {
                    row[code] = teamValue;
                    updated = true;
                }
            });

            if (updated) {
                const rowId = row[ROW_ID_KEY];
                if (typeof rowId === "string") {
                    syncOppOwnerTeamColumns(rowId, teamValue);
                }
            }
        });
    }, [oppOwnerTeamColumnCodes, computeOppOwnerTeamValue, syncOppOwnerTeamColumns]);

    const destroyGrids = useCallback(() => {
        clearInlineValidationHighlights();
        tenderV2DefaultSortAppliedRef.current = false;
        splitSyncRef.current.disposeCallbacks.forEach(dispose => {
            try {
                dispose();
            } catch (error) {
                void error;
            }
        });
        splitSyncRef.current.disposeCallbacks = [];
        splitSyncRef.current.isSyncing = false;
        splitSyncRef.current.scrollLockKey = null;
        splitSyncRef.current.lastVisibleRowIds = null;
        getActiveGrids().forEach(grid => {
            try {
                grid.destroy();
            } catch (error) {
                void error;
            }
        });
        gridInstancesRef.current = { single: null, left: null, right: null };
    }, [clearInlineValidationHighlights, getActiveGrids]);

    const getRowKeyMap = useCallback((instance: Grid | null | undefined): Map<number | string, string> | null => {
        if (!instance) {
            return null;
        }
        let map = rowKeyIdMapRef.current.get(instance);
        if (!map) {
            map = new Map<number | string, string>();
            rowKeyIdMapRef.current.set(instance, map);
        }
        return map;
    }, []);

    const registerRowKeyId = useCallback(
        (instance: Grid | null | undefined, rowKey: number | string, rowId: string) => {
            if (!instance || rowKey === undefined || rowKey === null || !rowId) {
                return;
            }
            const map = getRowKeyMap(instance);
            if (!map) {
                return;
            }
            map.set(rowKey, rowId);
        },
        [getRowKeyMap]
    );

    const syncGridRowCountsWithData = useCallback(() => {
        const totalRows = dataRef.current.length;
        if (totalRows <= 0) {
            return;
        }

        getActiveGrids().forEach(instance => {
            if (!instance || typeof instance.getRowCount !== "function") {
                return;
            }

            const currentCount = instance.getRowCount();
            if (currentCount >= totalRows) {
                return;
            }

            const rawColumns = typeof (instance as any).getColumns === "function" ? (instance as any).getColumns() : [];
            const columnNames = rawColumns.map((column: any) => column?.name).filter(Boolean);

            for (let index = currentCount; index < totalRows; index += 1) {
                const sourceRow = dataRef.current[index];
                const appendPayload: Record<string, any> = { [ROW_ID_KEY]: sourceRow[ROW_ID_KEY] };
                const sourceRowKey = (sourceRow as any)?.rowKey;
                if (sourceRowKey !== undefined && sourceRowKey !== null) {
                    appendPayload.rowKey = sourceRowKey;
                }
                if (Object.prototype.hasOwnProperty.call(sourceRow, "parentRowKey")) {
                    appendPayload.parentRowKey = (sourceRow as any).parentRowKey;
                }

                columnNames.forEach((columnName: string) => {
                    appendPayload[columnName] = sourceRow[columnName] ?? null;
                });

                try {
                    const appendOptions: Record<string, any> = { focus: false };
                    const parentKey = (sourceRow as any)?.parentRowKey;
                    if (parentKey !== undefined && parentKey !== null && parentKey !== "") {
                        appendOptions.parentRowKey = parentKey;
                    }

                    instance.appendRow({ ...appendPayload }, appendOptions);
                    const appendedRow = instance.getRowAt?.(instance.getRowCount() - 1) as any;
                    if (
                        appendedRow &&
                        appendedRow.rowKey !== undefined &&
                        appendedRow.rowKey !== null &&
                        typeof sourceRow[ROW_ID_KEY] === "string"
                    ) {
                        registerRowKeyId(instance, appendedRow.rowKey, sourceRow[ROW_ID_KEY] as string);
                        if (sourceRowKey === undefined || sourceRowKey === null) {
                            (sourceRow as any).rowKey = appendedRow.rowKey;
                        }
                    }
                } catch (error) {
                    void error;
                    break;
                }
            }
        });
    }, [getActiveGrids, registerRowKeyId]);
    const ensureRowIdForRowKey = useCallback(
        (instance: Grid, rowKey: number | string, rowData?: Record<string, any>): string => {
            const map = getRowKeyMap(instance);
            if (!map) {
                return generateRowId();
            }

            const cached = map.get(rowKey);
            if (cached) {
                return cached;
            }

            const source = rowData ?? ((instance as any).getRow?.(rowKey) as Record<string, any> | undefined);
            const rowId =
                typeof source?.[ROW_ID_KEY] === "string" && source[ROW_ID_KEY]
                    ? (source[ROW_ID_KEY] as string)
                    : generateRowId();

            map.set(rowKey, rowId);

            if (source && typeof source === "object") {
                try {
                    source[ROW_ID_KEY] = rowId;
                } catch (error) {
                    void error;
                    /* no-op */
                }
            }

            return rowId;
        },
        [generateRowId, getRowKeyMap]
    );

    const refreshRowKeyMapForInstance = useCallback(
        (instance: Grid | null | undefined) => {
            if (!instance || typeof instance.getRowCount !== "function" || typeof instance.getRowAt !== "function") {
                return;
            }

            const map = getRowKeyMap(instance);
            if (!map) {
                return;
            }

            map.clear();

            const count = instance.getRowCount();
            for (let index = 0; index < count; index += 1) {
                const row = instance.getRowAt(index) as Record<string, any> | null;
                if (!row) {
                    continue;
                }
                const rowKey = (row as any).rowKey;
                if (rowKey === undefined || rowKey === null) {
                    continue;
                }
                const rowId =
                    typeof row[ROW_ID_KEY] === "string" && row[ROW_ID_KEY]
                        ? (row[ROW_ID_KEY] as string)
                        : generateRowId();
                map.set(rowKey, rowId);
                if (!row[ROW_ID_KEY]) {
                    try {
                        row[ROW_ID_KEY] = rowId;
                    } catch (error) {
                        void error;
                        /* no-op */
                    }
                }
            }
        },
        [generateRowId, getRowKeyMap]
    );

    const applyViewStateToTarget = useCallback(
        (source: Grid | null | undefined, target: Grid | null | undefined, visibleRowIds?: Set<string> | null) => {
            if (!source || !target) {
                return;
            }

            const filteredRowIds: Set<string> | null =
                visibleRowIds === undefined ? splitSyncRef.current.lastVisibleRowIds : visibleRowIds ?? null;

            const sourceMap = getRowKeyMap(source);
            const targetMap = getRowKeyMap(target);
            const targetRowKeyByRowId = new Map<string, number | string>();
            const targetRowById = new Map<string, Record<string, any>>();

            if (targetMap) {
                targetMap.forEach((rowId, rowKey) => {
                    if (typeof rowId !== "string") {
                        return;
                    }
                    targetRowKeyByRowId.set(rowId, rowKey);
                    try {
                        const row =
                            typeof (target as any)?.getRow === "function"
                                ? ((target as any).getRow(rowKey) as Record<string, any> | null)
                                : null;
                        if (row) {
                            targetRowById.set(rowId, row);
                        }
                    } catch (error) {
                        void error;
                        /* ignore row lookup errors */
                    }
                });
            }

            const dataById = new Map<string, Record<string, any>>();
            dataRef.current.forEach(row => {
                const rowId = row?.[ROW_ID_KEY];
                if (typeof rowId === "string") {
                    dataById.set(rowId, row);
                }
            });

            let sourceRows: Array<Record<string, any>> = [];
            try {
                if (filteredRowIds && typeof (source as any)?.getFilteredData === "function") {
                    sourceRows = ((source as any).getFilteredData() as Array<Record<string, any>>) ?? [];
                } else {
                    sourceRows =
                        typeof (source as any)?.getData === "function"
                            ? ((source as any).getData() as Array<Record<string, any>>)
                            : [];
                }
            } catch (error) {
                void error;
                return;
            }

            if (!Array.isArray(sourceRows)) {
                sourceRows = [];
            }

            if (filteredRowIds && sourceRows.length) {
                sourceRows = sourceRows.filter(row => {
                    if (!row || typeof row !== "object") {
                        return false;
                    }
                    const directId =
                        typeof row?.[ROW_ID_KEY] === "string" && row[ROW_ID_KEY] ? (row[ROW_ID_KEY] as string) : null;
                    if (directId && filteredRowIds.has(directId)) {
                        return true;
                    }
                    const rowKey = (row as any)?.rowKey;
                    if (rowKey !== undefined && rowKey !== null && sourceMap) {
                        const mappedId = sourceMap.get(rowKey);
                        if (typeof mappedId === "string" && filteredRowIds.has(mappedId)) {
                            return true;
                        }
                    }
                    return false;
                });
            }

            const clones: Record<string, any>[] = [];
            const seenRowIds = new Set<string>();

            sourceRows.forEach(row => {
                let rowId =
                    typeof row?.[ROW_ID_KEY] === "string" && row[ROW_ID_KEY] ? (row[ROW_ID_KEY] as string) : null;

                if (!rowId && sourceMap) {
                    const rowKey = (row as any)?.rowKey;
                    if (rowKey !== undefined && rowKey !== null) {
                        const mappedId = sourceMap.get(rowKey);
                        if (typeof mappedId === "string") {
                            rowId = mappedId;
                        }
                    }
                }

                if (!rowId) {
                    const rowKey = (row as any)?.rowKey;
                    if (rowKey !== undefined && rowKey !== null) {
                        try {
                            rowId = ensureRowIdForRowKey(source, rowKey, row);
                        } catch (error) {
                            void error;
                            /* no-op */
                        }
                    }
                }

                if (!rowId) {
                    return;
                }

                if (filteredRowIds && !filteredRowIds.has(rowId)) {
                    return;
                }

                if (seenRowIds.has(rowId)) {
                    return;
                }

                const baseRow = dataById.get(rowId) ?? targetRowById.get(rowId) ?? row;

                const preparedRow: Record<string, any> = { ...baseRow, [ROW_ID_KEY]: rowId };
                const resolvedRowKey =
                    (baseRow as any)?.rowKey ?? targetRowKeyByRowId.get(rowId) ?? (row as any)?.rowKey ?? undefined;

                if (resolvedRowKey !== undefined && resolvedRowKey !== null) {
                    preparedRow.rowKey = resolvedRowKey;
                }

                const parentUniqueValue =
                    extractParentUniqueRowValue(row) ?? extractParentUniqueRowValue(baseRow) ?? null;
                const treeState = getTreeStateFromRow(row) ?? getTreeStateFromRow(baseRow);
                const shouldSkipTreeChild = Boolean(parentUniqueValue) && treeState?.hidden === true;
                if (shouldSkipTreeChild) {
                    seenRowIds.add(rowId);
                    return;
                }

                clones.push(cloneRowForGrid(preparedRow));
                seenRowIds.add(rowId);
            });

            if (!clones.length) {
                const noVisibleRows = filteredRowIds !== null ? filteredRowIds.size === 0 : sourceRows.length === 0;
                if (noVisibleRows) {
                    try {
                        target.resetData([]);
                        refreshRowKeyMapForInstance(target);
                    } catch (error) {
                        void error;
                    }
                } else {
                }
                return;
            }

            try {
                target.resetData(clones);
                refreshRowKeyMapForInstance(target);
            } catch (error) {
                void error;
            }
        },
        [dataRef, ensureRowIdForRowKey, getRowKeyMap, refreshRowKeyMapForInstance]
    );

    const upsertRowFromGrid = useCallback(
        (
            instance: Grid,
            rowKey: number | string
        ): { rowId: string; row: Record<string, any>; isNew: boolean } | null => {
            const gridAny = instance as any;
            const row = gridAny.getRow ? (gridAny.getRow(rowKey) as Record<string, any> | undefined) : undefined;
            if (!row) {
                return null;
            }

            const rowId = ensureRowIdForRowKey(instance, rowKey, row);
            const resolvedRowKey = (row as any)?.rowKey ?? rowKey;
            let targetRow = dataRef.current.find(item => item[ROW_ID_KEY] === rowId);
            let isNew = false;

            let previousTeamValue: string | undefined;

            if (!targetRow) {
                targetRow = { [ROW_ID_KEY]: rowId };
                dataRef.current = [...dataRef.current, targetRow];
                isNew = true;
            }

            if (resolvedRowKey !== undefined && resolvedRowKey !== null) {
                targetRow.rowKey = resolvedRowKey;
                (row as any).rowKey = resolvedRowKey;
            }

            if (!isNew && oppOwnerTeamColumnCodes.length) {
                previousTeamValue = oppOwnerTeamColumnCodes.length
                    ? (targetRow[oppOwnerTeamColumnCodes[0]] as string | undefined)
                    : undefined;
            }

            columns.forEach(column => {
                if (Object.prototype.hasOwnProperty.call(row, column.code)) {
                    targetRow![column.code] = row[column.code] ?? null;
                } else if (isNew && typeof targetRow![column.code] === "undefined") {
                    targetRow![column.code] = null;
                }
            });

            if (oppOwnerTeamColumnCodes.length) {
                const teamValue = computeOppOwnerTeamValue(targetRow);
                oppOwnerTeamColumnCodes.forEach(code => {
                    targetRow![code] = teamValue;
                });
                if (isNew || teamValue !== previousTeamValue) {
                    syncOppOwnerTeamColumns(rowId, teamValue);
                }
            }

            return { rowId, row: targetRow, isNew };
        },
        [ensureRowIdForRowKey, columns, oppOwnerTeamColumnCodes, computeOppOwnerTeamValue, syncOppOwnerTeamColumns]
    );

    const processPasteChanges = useCallback(
        (instance: Grid, changes: any[]) => {
            if (!Array.isArray(changes) || !changes.length) {
                return;
            }

            const processedKeys = new Set<number | string>();
            let didAppendRow = false;

            changes.forEach(change => {
                const rowKey = change?.rowKey;
                if (rowKey === undefined || rowKey === null) {
                    return;
                }

                if (processedKeys.has(rowKey)) {
                    return;
                }

                processedKeys.add(rowKey);

                const result = upsertRowFromGrid(instance, rowKey);
                if (result?.isNew) {
                    didAppendRow = true;
                }
            });

            if (didAppendRow) {
                syncGridRowCountsWithData();
            }
        },
        [upsertRowFromGrid, syncGridRowCountsWithData]
    );

    const resetAllGrids = useCallback(() => {
        clearInlineValidationHighlights();
        const grids = getActiveGrids();
        if (!grids.length) {
            return;
        }
        grids.forEach(grid => {
            const clonedData = dataRef.current.map(row => ({ ...row }));
            grid.resetData(clonedData);
            refreshRowKeyMapForInstance(grid);
        });
    }, [clearInlineValidationHighlights, getActiveGrids, refreshRowKeyMapForInstance]);

    const hideColumnsByCode = useCallback(
        (columnCodes: string[]) => {
            if (!Array.isArray(columnCodes) || !columnCodes.length) {
                return;
            }

            const activeGrids = getActiveGrids();
            if (!activeGrids.length) {
                return;
            }

            const updatedColumnCodes = new Set<string>();
            activeGrids.forEach(grid => {
                const gridAny = grid as any;
                const hasGetColumn = typeof gridAny?.getColumn === "function";
                const hasHideColumn = typeof gridAny?.hideColumn === "function";

                if (!hasGetColumn || !hasHideColumn) {
                    return;
                }

                const hiddenColumns: string[] = [];
                const missingColumns: string[] = [];

                columnCodes.forEach(columnCode => {
                    if (!shouldApplyColumnToggle(grid, columnCode)) {
                        return;
                    }

                    if (gridAny.getColumn(columnCode)) {
                        gridAny.hideColumn(columnCode);
                        hiddenColumns.push(columnCode);
                        updatedColumnCodes.add(columnCode);
                    } else {
                        missingColumns.push(columnCode);
                    }
                });

                if (missingColumns.length) {
                }
            });

            if (updatedColumnCodes.size) {
                updateTrackedColumnVisibility(Array.from(updatedColumnCodes), true);
            }
        },
        [getActiveGrids, gridId, shouldApplyColumnToggle, updateTrackedColumnVisibility]
    );

    const showColumnsByCode = useCallback(
        (columnCodes: string[]) => {
            if (!Array.isArray(columnCodes) || !columnCodes.length) {
                return;
            }

            const activeGrids = getActiveGrids();
            if (!activeGrids.length) {
                return;
            }

            const updatedColumnCodes = new Set<string>();
            activeGrids.forEach(grid => {
                columnCodes.forEach(columnCode => {
                    if (!shouldApplyColumnToggle(grid, columnCode)) {
                        return;
                    }

                    if (grid.getColumn(columnCode)) {
                        grid.showColumn(columnCode);
                        updatedColumnCodes.add(columnCode);
                    }
                });
            });

            if (updatedColumnCodes.size) {
                updateTrackedColumnVisibility(Array.from(updatedColumnCodes), false);
            }
        },
        [getActiveGrids, shouldApplyColumnToggle, updateTrackedColumnVisibility]
    );

    const blockEditColumnsByCode = useCallback(
        (columnCodes: string[]) => {
            if (!Array.isArray(columnCodes) || !columnCodes.length) {
                return;
            }

            let didUpdate = false;

            columnCodes.forEach(columnCode => {
                const normalizedCode = normalizeColumnCode(columnCode);
                if (!normalizedCode) {
                    return;
                }

                blockedEditColumnCodesRef.current.add(normalizedCode);
                allowedEditColumnCodesRef.current.delete(normalizedCode);
                didUpdate = true;
            });

            if (didUpdate) {
                applyEditableOverridesToColumns();
            }
        },
        [applyEditableOverridesToColumns]
    );

    const allowEditColumnsByCode = useCallback(
        (columnCodes: string[]) => {
            if (!Array.isArray(columnCodes) || !columnCodes.length) {
                return;
            }

            let didUpdate = false;

            columnCodes.forEach(columnCode => {
                const normalizedCode = normalizeColumnCode(columnCode);
                if (!normalizedCode) {
                    return;
                }

                blockedEditColumnCodesRef.current.delete(normalizedCode);
                if (allColumnsEditBlockedRef.current) {
                    allowedEditColumnCodesRef.current.add(normalizedCode);
                } else {
                    allowedEditColumnCodesRef.current.delete(normalizedCode);
                }
                didUpdate = true;
            });

            if (didUpdate) {
                applyEditableOverridesToColumns();
            }
        },
        [applyEditableOverridesToColumns]
    );

    const blockEditAllColumns = useCallback(() => {
        allColumnsEditBlockedRef.current = true;
        allowedEditColumnCodesRef.current.clear();
        applyEditableOverridesToColumns();
    }, [applyEditableOverridesToColumns]);

    const allowEditAllColumns = useCallback(() => {
        allColumnsEditBlockedRef.current = false;
        blockedEditColumnCodesRef.current.clear();
        allowedEditColumnCodesRef.current.clear();
        applyEditableOverridesToColumns();
    }, [applyEditableOverridesToColumns]);

    const getPrimaryGrid = useCallback((): Grid | null => {
        const { single, left } = gridInstancesRef.current;
        return single ?? left ?? null;
    }, []);

    const handleDetailButtonClick = useCallback(
        (rowKey: number | string | null | undefined, sourceGrid?: Grid | null) => {
            if (!shouldShowDetailButton || !onDetailClick || !onDetailClick.canExecute) {
                return;
            }

            if (rowKey === null || rowKey === undefined) {
                return;
            }

            const candidates: Array<Grid | null | undefined> = [sourceGrid, getPrimaryGrid()];
            const seen = new Set<Grid>();

            candidates.forEach(instance => {
                if (!instance || seen.has(instance)) {
                    return;
                }
                seen.add(instance);
                try {
                    if (typeof instance.uncheckAll === "function") {
                        instance.uncheckAll();
                    }
                    instance.check(rowKey);
                } catch {
                    /* no-op */
                }
            });

            onDetailClick.execute();
        },
        [shouldShowDetailButton, onDetailClick, getPrimaryGrid]
    );

    const onGridMounted = useCallback(() => {
        if (gridId) {
            setLoaded(true);
        }

        if (progressIdRef.current) {
            window.mx.ui.hideProgress(progressIdRef.current);
            progressIdRef.current = null;

            if (gridId) {
                const eventName = `${gridId}loaded`;
                window.dispatchEvent(new CustomEvent(eventName, { detail: { gridId } }));
            }
        }
    }, [gridId]);

    const updateDataRow = useCallback(
        (grid: Grid, rowKey: number | string, columnName: string, value: any) => {
            const row = (grid as any).getRow?.(rowKey) as Record<string, any> | undefined;
            if (!row) {
                return value;
            }

            const rowId = ensureRowIdForRowKey(grid, rowKey, row);
            let targetRow = dataRef.current.find(item => item[ROW_ID_KEY] === rowId);
            let didCreateRow = false;
            const resolvedRowKey = (row as any)?.rowKey ?? rowKey;

            if (!targetRow) {
                targetRow = { [ROW_ID_KEY]: rowId };
                columns.forEach(column => {
                    targetRow![column.code] = row[column.code] ?? null;
                });
                dataRef.current = [...dataRef.current, targetRow];
                didCreateRow = true;
            }

            if (resolvedRowKey !== undefined && resolvedRowKey !== null) {
                targetRow!.rowKey = resolvedRowKey;
                (row as any).rowKey = resolvedRowKey;
            }

            const normalizedColumnName = normalizeColumnCode(columnName);
            const targetColumn = columns.find(column => normalizeColumnCode(column.code) === normalizedColumnName);
            const resolvedColumnName = targetColumn?.code ?? columnName;
            const cpsCodeId = extractCpsCodeId(targetColumn?.valueType);
            const isPickupColumn = isCpsPickupValueType(targetColumn?.valueType);
            const isTenderTeuColumn = targetColumn?.valueType === TENDER_TEU_VALUE_TYPE;
            const isTenderTeuDependencyColumn =
                tenderTeuColumnCodes.length > 0 && tenderTeuDependencyColumnCodes.has(normalizedColumnName);
            let nextValue = value;

            if (isTenderTeuColumn) {
                recomputeTenderTeuForRow(rowId, targetRow!, [row]);
                return targetRow![resolvedColumnName];
            }

            if (targetColumn?.valueType === "DATE") {
                const normalizedValue = normalizeGridDateValue(value);
                const comparableValue =
                    value instanceof Date
                        ? formatDateForGridInput(value)
                        : typeof value === "string"
                        ? value.trim()
                        : value === null || value === undefined
                        ? ""
                        : String(value);

                if (normalizedValue !== comparableValue) {
                    try {
                        if (typeof (grid as any)?.setValue === "function") {
                            (grid as any).setValue(rowKey, resolvedColumnName, normalizedValue, true);
                        }
                    } catch (error) {
                        void error;
                    }
                }

                nextValue = normalizedValue;
            }

            const shouldRecomputeTeam = oppOwnerTeamColumnCodes.length
                ? oppOwnerColumnCodes.includes(resolvedColumnName) ||
                  oppOwnerTeamColumnCodes.includes(resolvedColumnName)
                : false;

            const recomputeTeam = () => {
                if (!shouldRecomputeTeam) {
                    return;
                }
                const teamValue = computeOppOwnerTeamValue(targetRow!);
                oppOwnerTeamColumnCodes.forEach(code => {
                    targetRow![code] = teamValue;
                });
                syncOppOwnerTeamColumns(rowId, teamValue);
            };

            const applyFinalValue = (resolvedValue: any) => {
                targetRow![resolvedColumnName] = resolvedValue;
                row[resolvedColumnName] = resolvedValue;

                recomputeTeam();
                if (isTenderTeuDependencyColumn) {
                    recomputeTenderTeuForRow(rowId, targetRow!, [row]);
                }

                if (didCreateRow) {
                    syncGridRowCountsWithData();
                }

                if (oppOwnerColumnCodes.includes(resolvedColumnName)) {
                    ensureEmployeesForRows([targetRow!])
                        .then(() => {
                            recomputeTeam();
                        })
                        .catch(() => {
                            /* no-op */
                        });
                }
            };

            if (cpsCodeId || isPickupColumn) {
                const targetOriginalSource = targetRow![CPS_ORIGINAL_MAP_KEY];
                const rowOriginalSource = row[CPS_ORIGINAL_MAP_KEY];

                const targetOriginalMap = isRecord(targetOriginalSource)
                    ? (targetOriginalSource as CpsOriginalValueMap)
                    : undefined;
                const rowOriginalMap = isRecord(rowOriginalSource)
                    ? (rowOriginalSource as CpsOriginalValueMap)
                    : undefined;

                let originalMap: CpsOriginalValueMap;
                if (targetOriginalMap && rowOriginalMap) {
                    if (targetOriginalMap === rowOriginalMap) {
                        originalMap = targetOriginalMap;
                    } else {
                        originalMap = { ...targetOriginalMap, ...rowOriginalMap };
                        targetRow![CPS_ORIGINAL_MAP_KEY] = originalMap;
                        row[CPS_ORIGINAL_MAP_KEY] = originalMap;
                    }
                } else if (targetOriginalMap) {
                    originalMap = targetOriginalMap;
                    row[CPS_ORIGINAL_MAP_KEY] = originalMap;
                } else if (rowOriginalMap) {
                    originalMap = rowOriginalMap;
                    targetRow![CPS_ORIGINAL_MAP_KEY] = originalMap;
                } else {
                    originalMap = {};
                    targetRow![CPS_ORIGINAL_MAP_KEY] = originalMap;
                    row[CPS_ORIGINAL_MAP_KEY] = originalMap;
                }

                if (nextValue === null || nextValue === undefined || nextValue === "") {
                    delete originalMap[resolvedColumnName];
                    if (!Object.keys(originalMap).length) {
                        delete targetRow![CPS_ORIGINAL_MAP_KEY];
                        delete row[CPS_ORIGINAL_MAP_KEY];
                    }
                    applyFinalValue(nextValue);
                    syncColumnValueAcrossGrids(rowId, resolvedColumnName, nextValue);
                    return nextValue;
                }

                originalMap[resolvedColumnName] = nextValue;
                const normalized = String(nextValue);

                void (async () => {
                    let mappedValue: string | undefined;
                    try {
                        if (cpsCodeId) {
                            mappedValue = await getCpsDisplayValue(cpsCodeId, normalized);
                        } else {
                            mappedValue = await getCpsPickupDisplayValue(normalized);
                        }
                    } catch (error) {
                        void error;
                        const errorKey = cpsCodeId ?? "CPS_PICKUP";
                    }

                    const latestSource = targetRow![CPS_ORIGINAL_MAP_KEY];
                    if (!isRecord(latestSource)) {
                        return;
                    }

                    const latestOriginal = (latestSource as CpsOriginalValueMap)[resolvedColumnName];
                    if (latestOriginal === undefined || String(latestOriginal) !== normalized) {
                        return;
                    }

                    const resolvedValue = mappedValue ?? nextValue;
                    applyFinalValue(resolvedValue);
                    syncColumnValueAcrossGrids(rowId, resolvedColumnName, resolvedValue);
                })();

                return nextValue;
            }

            applyFinalValue(nextValue);
            return nextValue;
        },
        [
            ensureRowIdForRowKey,
            columns,
            oppOwnerColumnCodes,
            oppOwnerTeamColumnCodes,
            computeOppOwnerTeamValue,
            syncOppOwnerTeamColumns,
            syncGridRowCountsWithData,
            getCpsDisplayValue,
            getCpsPickupDisplayValue,
            syncColumnValueAcrossGrids,
            ensureEmployeesForRows,
            tenderTeuColumnCodes,
            tenderTeuDependencyColumnCodes,
            recomputeTenderTeuForRow
        ]
    );

    interface OnInputActionChange {
        rowKey: number | string;
        rowId: string;
        columnName: string;
        value: any;
        previousValue: any;
    }

    const rollbackOnInputChange = useCallback(
        (grid: Grid, change: OnInputActionChange) => {
            const currentRow = (grid as any)?.getRow?.(change.rowKey) as Record<string, any> | undefined;
            if (currentRow && !Object.is(currentRow[change.columnName], change.value)) {
                return;
            }

            const rollbackValue = change.previousValue === undefined ? null : change.previousValue;
            markOnInputActionSuppressed(change.rowKey, change.columnName);

            try {
                grid.setValue(change.rowKey, change.columnName, rollbackValue, false);
            } catch (error) {
                onInputActionSuppressionRef.current.delete(`${change.rowKey}::${change.columnName}`);
                void error;
            }

            const updatedValue = updateDataRow(grid, change.rowKey, change.columnName, rollbackValue);
            const resolvedRollbackValue = updatedValue === undefined ? rollbackValue : updatedValue;

            if (change.rowId) {
                syncColumnValueAcrossGrids(change.rowId, change.columnName, resolvedRollbackValue);
            }
        },
        [syncColumnValueAcrossGrids, updateDataRow]
    );

    const executeOnInputActions = useCallback(
        async (grid: Grid, changes: OnInputActionChange[]) => {
            if (!changes.length || !normalizedOnInputActions.size) {
                return;
            }

            for (const change of changes) {
                const normalizedCode = normalizeColumnCode(change.columnName);
                if (!normalizedCode) {
                    continue;
                }

                if (Object.is(change.value, change.previousValue)) {
                    continue;
                }

                const actionEntry = normalizedOnInputActions.get(normalizedCode);

                if (actionEntry) {
                    if (window.pantosGrid[actionEntry.targetGridId]) {
                        const rowIsExists = window.pantosGrid[actionEntry.targetGridId].checkRowByLaneId(change.value);

                        if (rowIsExists) {
                            setTimeout(() => {
                                rollbackOnInputChange(grid, change);

                                window.mx.ui.confirmation({
                                    content:
                                        "A lane with the same Lane ID as a previously requested lane already exists. Would you like to replace it?",
                                    proceed: "Replace",
                                    cancel: "Cancel",
                                    handler: function () {
                                        markOnInputActionSuppressed(change.rowKey, change.columnName);
                                        try {
                                            grid.setValue(change.rowKey, change.columnName, change.value, false);
                                        } catch (error) {
                                            onInputActionSuppressionRef.current.delete(
                                                `${change.rowKey}::${change.columnName}`
                                            );
                                            void error;
                                        }
                                    }
                                });
                            }, 0);
                        }

                        // if (!result) {
                        //     rollbackOnInputChange(grid, change);
                        // }
                    }
                }
            }
        },
        [normalizedOnInputActions, rollbackOnInputChange]
    );

    const extractChangeValue = (change: any): any => {
        if (change && Object.prototype.hasOwnProperty.call(change, "value")) {
            return change.value;
        }
        if (change && Object.prototype.hasOwnProperty.call(change, "nextValue")) {
            return change.nextValue;
        }
        return undefined;
    };

    const buildValidationMapForInstance = (instance: Grid): Map<string, (value: unknown) => boolean> => {
        const validators = new Map<string, (value: unknown) => boolean>();

        if (!instance) {
            return validators;
        }

        try {
            const columns = typeof (instance as any)?.getColumns === "function" ? (instance as any).getColumns() : [];
            if (Array.isArray(columns)) {
                columns.forEach((column: any) => {
                    if (!column || !column.name) {
                        return;
                    }
                    const validation = column.validation;
                    const validatorFn =
                        validation && typeof validation.validatorFn === "function" ? validation.validatorFn : null;

                    if (validatorFn) {
                        validators.set(column.name, validatorFn);
                    }
                });
            }
        } catch (error) {
            void error;
        }

        return validators;
    };

    const partitionPasteChangesByValidity = (instance: Grid, changes: any[]) => {
        if (!Array.isArray(changes) || !changes.length) {
            return { validChanges: [] as any[], invalidChanges: [] as any[] };
        }

        const validators = buildValidationMapForInstance(instance);

        if (!validators.size) {
            return { validChanges: changes, invalidChanges: [] as any[] };
        }

        const validChanges: any[] = [];
        const invalidChanges: any[] = [];

        changes.forEach(change => {
            const columnName = change?.columnName;
            const validator = columnName ? validators.get(columnName) : undefined;

            if (!validator) {
                validChanges.push(change);
                return;
            }

            let isValid = true;
            try {
                isValid = validator(extractChangeValue(change));
            } catch (error) {
                void error;
                isValid = false;
            }

            if (isValid) {
                validChanges.push(change);
            } else {
                invalidChanges.push(change);
            }
        });

        return { validChanges, invalidChanges };
    };

    const rollbackInvalidPasteChanges = (instance: Grid, invalidChanges: any[]) => {
        if (!invalidChanges.length) {
            return;
        }

        const previousSyncing = splitSyncRef.current.isSyncing;
        splitSyncRef.current.isSyncing = true;

        try {
            invalidChanges.forEach(change => {
                const rowKey = change?.rowKey;
                const columnName = change?.columnName;

                if (rowKey === undefined || rowKey === null || !columnName) {
                    return;
                }

                const hasPrevValue = Object.prototype.hasOwnProperty.call(change, "prevValue");
                const rollbackValue = hasPrevValue ? change.prevValue : null;

                markOnInputActionSuppressed(rowKey, columnName);

                try {
                    instance.setValue(rowKey, columnName, rollbackValue, false);
                } catch (error) {
                    void error;
                }
            });
        } finally {
            splitSyncRef.current.isSyncing = previousSyncing;
        }
    };

    const setupSplitSynchronization = useCallback(
        (leftInstance: Grid, rightInstance: Grid, columnInfo: { left: GridColumn[]; right: GridColumn[] }) => {
            const leftColumnSet = new Set(columnInfo.left.map(column => column.code));
            const rightColumnSet = new Set(columnInfo.right.map(column => column.code));

            const registerDispose = (dispose: () => void) => {
                splitSyncRef.current.disposeCallbacks.push(dispose);
            };

            const sanitizeFilterState = (filters: Filter[] | null | undefined): SyncedFilterState => {
                if (!Array.isArray(filters)) {
                    return [];
                }

                return filters
                    .filter(filter => filter && Array.isArray(filter.state))
                    .map(filter => ({
                        columnName: filter.columnName,
                        operator: filter.operator,
                        type: filter.type,
                        state: filter.state.map(condition => ({ ...condition }))
                    }));
            };

            const applyFilterStateToInstance = (instance: Grid | null, filters: SyncedFilterState) => {
                if (!instance) {
                    return;
                }

                const nextMap = new Map(filters.map(filter => [filter.columnName, filter]));
                const currentFiltersRaw =
                    typeof instance.getFilterState === "function"
                        ? (instance.getFilterState() as Filter[] | null)
                        : null;
                const currentFilters = Array.isArray(currentFiltersRaw) ? currentFiltersRaw : [];
                const currentMap = new Map(currentFilters.map(filter => [filter.columnName, filter]));

                currentMap.forEach((_value, columnName) => {
                    if (!nextMap.has(columnName)) {
                        try {
                            instance.unfilter(columnName);
                        } catch (error) {
                            void error;
                        }
                    }
                });

                filters.forEach(filter => {
                    const { columnName, state } = filter;
                    const columnInfo = (instance as any)?.store?.column?.allColumnMap?.[columnName];
                    if (!columnInfo?.filter) {
                        return;
                    }

                    if (!state.length) {
                        try {
                            instance.unfilter(columnName);
                        } catch (error) {
                            void error;
                        }
                        return;
                    }

                    if (filter.operator) {
                        columnInfo.filter.operator = filter.operator;
                    }

                    try {
                        instance.filter(
                            columnName,
                            state.map(condition => ({ ...condition }))
                        );
                    } catch (error) {
                        void error;
                    }
                });
            };

            const collectVisibleRowIds = (instance: Grid | null | undefined): Set<string> | null => {
                if (!instance) {
                    return null;
                }

                const visible = new Set<string>();
                const gridAny = instance as any;

                let candidates: Array<Record<string, any>> = [];

                if (typeof gridAny?.getFilteredData === "function") {
                    try {
                        const filtered = gridAny.getFilteredData();
                        if (Array.isArray(filtered)) {
                            candidates = filtered as Array<Record<string, any>>;
                        }
                    } catch (error) {
                        void error;
                        /* no-op */
                    }
                }

                if (!candidates.length) {
                    const storeData = gridAny?.store?.data;
                    if (storeData) {
                        try {
                            const filteredRawData = storeData.filteredRawData as Array<Record<string, any>>;
                            if (Array.isArray(filteredRawData)) {
                                candidates = filteredRawData;
                            }
                        } catch (error) {
                            void error;
                            /* no-op */
                        }
                    }
                }

                if (!candidates.length) {
                    return visible;
                }

                const rowKeyMap = getRowKeyMap(instance);

                candidates.forEach(row => {
                    if (!row || typeof row !== "object") {
                        return;
                    }

                    let rowId =
                        typeof row?.[ROW_ID_KEY] === "string" && row[ROW_ID_KEY] ? (row[ROW_ID_KEY] as string) : null;

                    if (!rowId && rowKeyMap) {
                        const rowKey = (row as any)?.rowKey;
                        if (rowKey !== undefined && rowKey !== null) {
                            const mapped = rowKeyMap.get(rowKey);
                            if (typeof mapped === "string") {
                                rowId = mapped;
                            }
                        }
                    }

                    if (!rowId) {
                        const rowKey = (row as any)?.rowKey;
                        if (rowKey !== undefined && rowKey !== null) {
                            rowId = ensureRowIdForRowKey(instance, rowKey, row);
                        }
                    }

                    if (rowId) {
                        visible.add(rowId);
                    }
                });

                return visible;
            };

            const cloneSortState = (sortState: SortState | null | undefined): SortState | null => {
                if (!sortState || !Array.isArray(sortState.columns) || !sortState.columns.length) {
                    return null;
                }

                const columns = sortState.columns
                    .filter(column => Boolean(column?.columnName) && column.columnName !== "sortKey")
                    .map(column => ({
                        columnName: column.columnName,
                        ascending: Boolean(column.ascending)
                    }));

                if (!columns.length) {
                    return null;
                }

                return {
                    useClient: Boolean(sortState.useClient),
                    columns
                };
            };

            const applySortStateToInstance = (instance: Grid | null, sortState: SortState | null) => {
                if (!instance) {
                    return;
                }

                const columnStore = (instance as any)?.store?.column;
                const columnMap: Record<string, any> = columnStore?.allColumnMap ?? {};

                const sanitizedColumns =
                    sortState && Array.isArray(sortState.columns)
                        ? sortState.columns.filter(column => {
                              if (!column?.columnName) {
                                  return false;
                              }
                              if (column.columnName === "sortKey") {
                                  return false;
                              }
                              return Boolean(columnMap[column.columnName]);
                          })
                        : [];

                if (!sanitizedColumns.length) {
                    try {
                        instance.unsort();
                    } catch (error) {
                        void error;
                    }
                    return;
                }

                try {
                    instance.unsort();
                } catch (error) {
                    void error;
                }

                sanitizedColumns.forEach((column, index) => {
                    try {
                        instance.sort(column.columnName, column.ascending, index > 0);
                    } catch (error) {
                        void error;
                    }
                });
            };

            const createFilterSyncHandler = (sourceSide: SplitSide, target: Grid | null) => (event: any) => {
                if (splitSyncRef.current.isSyncing) {
                    return;
                }

                const sanitized = sanitizeFilterState(event?.filterState as Filter[] | null | undefined);
                splitSyncRef.current.lastFilterState = sanitized.length ? sanitized : null;

                const sourceInstance = sourceSide === "left" ? leftInstance : rightInstance;

                if (sanitized.length && sourceInstance) {
                    splitSyncRef.current.lastVisibleRowIds = collectVisibleRowIds(sourceInstance);
                } else if (!sanitized.length) {
                    splitSyncRef.current.lastVisibleRowIds = null;
                }

                if (!target || !sourceInstance) {
                    return;
                }

                const previousSyncing = splitSyncRef.current.isSyncing;
                splitSyncRef.current.isSyncing = true;

                try {
                    applyViewStateToTarget(sourceInstance, target, splitSyncRef.current.lastVisibleRowIds);
                    applyFilterStateToInstance(target, sanitized);
                } catch (error) {
                    void error;
                } finally {
                    splitSyncRef.current.isSyncing = previousSyncing;
                }
            };

            const createSortSyncHandler = (sourceSide: SplitSide, target: Grid | null) => (event: any) => {
                if (splitSyncRef.current.isSyncing) {
                    return;
                }

                const sanitized = cloneSortState(event?.sortState as SortState | null | undefined);
                splitSyncRef.current.lastSortState = sanitized;

                const sourceInstance = sourceSide === "left" ? leftInstance : rightInstance;

                if (!target || !sourceInstance) {
                    return;
                }

                const previousSyncing = splitSyncRef.current.isSyncing;
                splitSyncRef.current.isSyncing = true;

                try {
                    applyViewStateToTarget(sourceInstance, target, splitSyncRef.current.lastVisibleRowIds);
                    applySortStateToInstance(target, sanitized);
                } catch (error) {
                    void error;
                } finally {
                    splitSyncRef.current.isSyncing = previousSyncing;
                }
            };

            const createAfterChangeHandler =
                (source: Grid, target: Grid, targetColumns: Set<string>) => (event: any) => {
                    let changes: any[] = Array.isArray(event?.changes) ? event.changes : [];
                    if (!changes.length) {
                        return;
                    }
                    if (splitSyncRef.current.isSyncing) {
                        return;
                    }

                    let invalidPasteChanges: any[] = [];

                    if (event?.origin === "paste") {
                        const { validChanges, invalidChanges } = partitionPasteChangesByValidity(source, changes);
                        changes = validChanges;
                        invalidPasteChanges = invalidChanges;

                        if (invalidPasteChanges.length) {
                            rollbackInvalidPasteChanges(source, invalidPasteChanges);
                        }

                        if (!changes.length) {
                            return;
                        }
                    }

                    const actionChanges: OnInputActionChange[] = [];
                    splitSyncRef.current.isSyncing = true;
                    try {
                        changes.forEach(change => {
                            const { rowKey, columnName } = change;
                            if (rowKey === undefined || rowKey === null || !columnName) {
                                return;
                            }

                            const shouldSkipOnInputAction = consumeOnInputActionSuppression(rowKey, columnName);
                            const normalizedColumnCode = normalizeColumnCode(columnName);
                            const hasOnInputAction =
                                Boolean(normalizedColumnCode) && normalizedOnInputActions.has(normalizedColumnCode);

                            const previousValue = Object.prototype.hasOwnProperty.call(change, "prevValue")
                                ? change.prevValue
                                : undefined;
                            const value = extractChangeValue(change);
                            const updatedValue = updateDataRow(source, rowKey, columnName, value);
                            const resolvedValue = updatedValue === undefined ? value : updatedValue;
                            const rowId = ensureRowIdForRowKey(source, rowKey);

                            if (hasOnInputAction && !shouldSkipOnInputAction) {
                                actionChanges.push({
                                    rowKey,
                                    rowId,
                                    columnName,
                                    value: resolvedValue,
                                    previousValue
                                });
                            }

                            if (targetColumns.has(columnName)) {
                                const rowIndex = source.getIndexOfRow(rowKey);
                                if (rowIndex > -1) {
                                    const targetRow = target.getRowAt(rowIndex);
                                    if (targetRow) {
                                        try {
                                            target.setValue(targetRow.rowKey, columnName, resolvedValue, false);
                                        } catch (error) {
                                            void error;
                                        }
                                    }
                                }
                            }
                        });
                    } finally {
                        splitSyncRef.current.isSyncing = false;
                    }

                    if (event?.origin === "paste") {
                        processPasteChanges(source, changes);
                    }

                    if (actionChanges.length) {
                        void executeOnInputActions(source, actionChanges);
                    }
                };

            const createRowCheckHandler = (source: Grid, target: Grid, method: "check" | "uncheck") => (event: any) => {
                if (splitSyncRef.current.isSyncing) {
                    return;
                }
                const rowKey = event?.rowKey;
                if (rowKey === undefined || rowKey === null) {
                    return;
                }

                executeCheckedAction();

                const rowIndex = source.getIndexOfRow(rowKey);
                if (rowIndex < 0) {
                    return;
                }

                const targetRow = target.getRowAt(rowIndex);
                if (!targetRow) {
                    return;
                }

                splitSyncRef.current.isSyncing = true;
                try {
                    if (method === "check") {
                        if (typeof (target as any).check === "function") {
                            target.check(targetRow.rowKey);
                        }
                    } else {
                        if (typeof (target as any).uncheck === "function") {
                            target.uncheck(targetRow.rowKey);
                        }
                    }
                } finally {
                    splitSyncRef.current.isSyncing = false;
                }
            };

            const createCheckAllHandler = (target: Grid, method: "checkAll" | "uncheckAll") => () => {
                if (splitSyncRef.current.isSyncing) {
                    return;
                }

                executeCheckedAction();

                splitSyncRef.current.isSyncing = true;
                try {
                    if (typeof (target as any)[method] === "function") {
                        (target as any)[method]();
                    }
                } finally {
                    splitSyncRef.current.isSyncing = false;
                }
            };

            const createTreeToggleHandler = (target: Grid, method: "expand" | "collapse") => (event: any) => {
                if (splitSyncRef.current.isSyncing) {
                    return;
                }
                const rowKey = event?.rowKey;
                if (rowKey === undefined || rowKey === null) {
                    return;
                }

                splitSyncRef.current.isSyncing = true;
                try {
                    if (typeof (target as any)[method] === "function") {
                        (target as any)[method](rowKey, event?.recursive ?? false);
                    }
                } finally {
                    splitSyncRef.current.isSyncing = false;
                }
            };

            const attachScrollSync = (sourceGrid: Grid, targetGrid: Grid, key: SplitSide) => {
                const prefix = `[NDGW:scroll-sync:${key}]`;
                const handler = (event: any) => {
                    if (!event) {
                        return;
                    }

                    const { scrollTop } = event;
                    if (typeof scrollTop !== "number" || !Number.isFinite(scrollTop)) {
                        return;
                    }

                    const lockKey = splitSyncRef.current.scrollLockKey;
                    if (lockKey && lockKey !== key) {
                        return;
                    }

                    splitSyncRef.current.scrollLockKey = key;
                    const previousSyncing = splitSyncRef.current.isSyncing;
                    splitSyncRef.current.isSyncing = true;

                    try {
                        const targetAny = targetGrid as any;
                        const viewportState: { scrollTop?: number } | undefined = targetAny?.store?.viewport;
                        const currentTop =
                            typeof viewportState?.scrollTop === "number" ? viewportState.scrollTop : undefined;

                        if (currentTop === scrollTop) {
                            return;
                        }

                        if (typeof targetGrid.setScrollTop === "function") {
                            targetGrid.setScrollTop(scrollTop);
                        } else if (typeof targetAny?.dispatch === "function") {
                            targetAny.dispatch("setScrollTop", scrollTop);
                        }
                    } catch (error) {
                        void error;
                        console.error(`${prefix} failed to mirror scroll state`, error);
                    } finally {
                        splitSyncRef.current.isSyncing = previousSyncing;
                        window.requestAnimationFrame(() => {
                            if (splitSyncRef.current.scrollLockKey === key) {
                                splitSyncRef.current.scrollLockKey = null;
                            }
                        });
                    }
                };

                sourceGrid.on("scroll", handler);

                registerDispose(() => {
                    sourceGrid.off("scroll", handler);

                    if (splitSyncRef.current.scrollLockKey === key) {
                        splitSyncRef.current.scrollLockKey = null;
                    }
                });
            };

            const leftAfterChange = createAfterChangeHandler(leftInstance, rightInstance, rightColumnSet);
            const rightAfterChange = createAfterChangeHandler(rightInstance, leftInstance, leftColumnSet);
            leftInstance.on("afterChange", leftAfterChange);
            rightInstance.on("afterChange", rightAfterChange);
            registerDispose(() => leftInstance.off("afterChange", leftAfterChange));
            registerDispose(() => rightInstance.off("afterChange", rightAfterChange));

            const leftCheck = createRowCheckHandler(leftInstance, rightInstance, "check");
            const leftUncheck = createRowCheckHandler(leftInstance, rightInstance, "uncheck");
            const rightCheck = createRowCheckHandler(rightInstance, leftInstance, "check");
            const rightUncheck = createRowCheckHandler(rightInstance, leftInstance, "uncheck");

            const leftSingleSelection = (event: any) => {
                const rowKey = event?.rowKey;
                enforceSingleSelection(leftInstance, rowKey);
            };
            const rightSingleSelection = (event: any) => {
                const rowKey = event?.rowKey;
                enforceSingleSelection(rightInstance, rowKey);
            };

            leftInstance.on("check", leftCheck);
            leftInstance.on("check", leftSingleSelection);
            leftInstance.on("uncheck", leftUncheck);
            rightInstance.on("check", rightCheck);
            rightInstance.on("check", rightSingleSelection);
            rightInstance.on("uncheck", rightUncheck);
            registerDispose(() => leftInstance.off("check", leftCheck));
            registerDispose(() => leftInstance.off("check", leftSingleSelection));
            registerDispose(() => leftInstance.off("uncheck", leftUncheck));
            registerDispose(() => rightInstance.off("check", rightCheck));
            registerDispose(() => rightInstance.off("check", rightSingleSelection));
            registerDispose(() => rightInstance.off("uncheck", rightUncheck));

            const leftCheckAll = createCheckAllHandler(rightInstance, "checkAll");
            const leftUncheckAll = createCheckAllHandler(rightInstance, "uncheckAll");
            const rightCheckAll = createCheckAllHandler(leftInstance, "checkAll");
            const rightUncheckAll = createCheckAllHandler(leftInstance, "uncheckAll");

            const leftCheckAllSingleSelection = () => {
                enforceSingleSelection(leftInstance, null);
            };
            const rightCheckAllSingleSelection = () => {
                enforceSingleSelection(rightInstance, null);
            };

            leftInstance.on("checkAll", leftCheckAll);
            leftInstance.on("checkAll", leftCheckAllSingleSelection);
            leftInstance.on("uncheckAll", leftUncheckAll);
            rightInstance.on("checkAll", rightCheckAll);
            rightInstance.on("checkAll", rightCheckAllSingleSelection);
            rightInstance.on("uncheckAll", rightUncheckAll);
            registerDispose(() => leftInstance.off("checkAll", leftCheckAll));
            registerDispose(() => leftInstance.off("checkAll", leftCheckAllSingleSelection));
            registerDispose(() => leftInstance.off("uncheckAll", leftUncheckAll));
            registerDispose(() => rightInstance.off("checkAll", rightCheckAll));
            registerDispose(() => rightInstance.off("checkAll", rightCheckAllSingleSelection));
            registerDispose(() => rightInstance.off("uncheckAll", rightUncheckAll));

            const leftExpand = createTreeToggleHandler(rightInstance, "expand");
            const leftCollapse = createTreeToggleHandler(rightInstance, "collapse");
            const rightExpand = createTreeToggleHandler(leftInstance, "expand");
            const rightCollapse = createTreeToggleHandler(leftInstance, "collapse");

            leftInstance.on("expand", leftExpand);
            leftInstance.on("collapse", leftCollapse);
            rightInstance.on("expand", rightExpand);
            rightInstance.on("collapse", rightCollapse);
            registerDispose(() => leftInstance.off("expand", leftExpand));
            registerDispose(() => leftInstance.off("collapse", leftCollapse));
            registerDispose(() => rightInstance.off("expand", rightExpand));
            registerDispose(() => rightInstance.off("collapse", rightCollapse));

            const leftFilterHandler = createFilterSyncHandler("left", rightInstance);
            const rightFilterHandler = createFilterSyncHandler("right", leftInstance);

            leftInstance.on("afterFilter", leftFilterHandler);
            leftInstance.on("afterUnfilter", leftFilterHandler);
            rightInstance.on("afterFilter", rightFilterHandler);
            rightInstance.on("afterUnfilter", rightFilterHandler);
            registerDispose(() => leftInstance.off("afterFilter", leftFilterHandler));
            registerDispose(() => leftInstance.off("afterUnfilter", leftFilterHandler));
            registerDispose(() => rightInstance.off("afterFilter", rightFilterHandler));
            registerDispose(() => rightInstance.off("afterUnfilter", rightFilterHandler));

            const leftSortHandler = createSortSyncHandler("left", rightInstance);
            const rightSortHandler = createSortSyncHandler("right", leftInstance);

            leftInstance.on("afterSort", leftSortHandler);
            leftInstance.on("afterUnsort", leftSortHandler);
            rightInstance.on("afterSort", rightSortHandler);
            rightInstance.on("afterUnsort", rightSortHandler);
            registerDispose(() => leftInstance.off("afterSort", leftSortHandler));
            registerDispose(() => leftInstance.off("afterUnsort", leftSortHandler));
            registerDispose(() => rightInstance.off("afterSort", rightSortHandler));
            registerDispose(() => rightInstance.off("afterUnsort", rightSortHandler));

            const applyStoredStates = () => {
                const previousSyncing = splitSyncRef.current.isSyncing;
                splitSyncRef.current.isSyncing = true;

                try {
                    const storedFilters = splitSyncRef.current.lastFilterState;
                    let activeFilters: SyncedFilterState | null = null;
                    if (storedFilters && storedFilters.length) {
                        activeFilters = storedFilters;
                        applyFilterStateToInstance(leftInstance, storedFilters);
                        applyFilterStateToInstance(rightInstance, storedFilters);
                    } else {
                        const existingFilters =
                            (typeof leftInstance.getFilterState === "function"
                                ? leftInstance.getFilterState()
                                : null) ??
                            (typeof rightInstance.getFilterState === "function"
                                ? rightInstance.getFilterState()
                                : null);

                        const sanitizedExisting = sanitizeFilterState(existingFilters as Filter[] | null | undefined);

                        if (sanitizedExisting.length) {
                            splitSyncRef.current.lastFilterState = sanitizedExisting;
                            activeFilters = sanitizedExisting;
                            applyFilterStateToInstance(leftInstance, sanitizedExisting);
                            applyFilterStateToInstance(rightInstance, sanitizedExisting);
                        }
                    }

                    if (activeFilters && activeFilters.length) {
                        const referenceInstance = leftInstance ?? rightInstance;
                        splitSyncRef.current.lastVisibleRowIds = collectVisibleRowIds(referenceInstance);
                    } else {
                        splitSyncRef.current.lastVisibleRowIds = null;
                    }

                    const storedSort = splitSyncRef.current.lastSortState;
                    if (storedSort) {
                        applySortStateToInstance(leftInstance, storedSort);
                        applySortStateToInstance(rightInstance, storedSort);
                    } else {
                        const leftSort =
                            typeof leftInstance.getSortState === "function"
                                ? cloneSortState(leftInstance.getSortState())
                                : null;
                        const rightSort =
                            typeof rightInstance.getSortState === "function"
                                ? cloneSortState(rightInstance.getSortState())
                                : null;
                        const initialSort = leftSort ?? rightSort;

                        if (initialSort) {
                            splitSyncRef.current.lastSortState = initialSort;
                            applySortStateToInstance(leftInstance, initialSort);
                            applySortStateToInstance(rightInstance, initialSort);
                        }
                    }

                    applyViewStateToTarget(leftInstance, rightInstance, splitSyncRef.current.lastVisibleRowIds);
                    applyViewStateToTarget(rightInstance, leftInstance, splitSyncRef.current.lastVisibleRowIds);
                } catch (error) {
                    void error;
                } finally {
                    splitSyncRef.current.isSyncing = previousSyncing;
                }
            };

            applyStoredStates();

            attachScrollSync(leftInstance, rightInstance, "left");
            attachScrollSync(rightInstance, leftInstance, "right");
        },
        [
            updateDataRow,
            processPasteChanges,
            enforceSingleSelection,
            applyViewStateToTarget,
            ensureRowIdForRowKey,
            getRowKeyMap,
            executeCheckedAction,
            executeOnInputActions,
            normalizedOnInputActions
        ]
    );

    const setupExcelLikeEditing = useCallback((instance: Grid) => {
        const registerDispose = (dispose: () => void) => {
            splitSyncRef.current.disposeCallbacks.push(dispose);
        };

        const gridElement = (instance as any)?.el as HTMLElement | null;
        if (!gridElement) {
            return;
        }

        const editingActivationModeRef: { current: "keyboard" | "mouse" | null } = { current: null };

        const isEditingActive = (): boolean => {
            return Boolean(gridElement.querySelector(".tui-grid-layer-editing"));
        };

        const markMouseActivatedEditing = () => {
            editingActivationModeRef.current = "mouse";
            window.requestAnimationFrame(() => {
                if (!isEditingActive()) {
                    editingActivationModeRef.current = null;
                }
            });
        };
        gridElement.addEventListener("dblclick", markMouseActivatedEditing, true);
        registerDispose(() => {
            gridElement.removeEventListener("dblclick", markMouseActivatedEditing, true);
        });

        const handleEditingStartEvent = () => {
            if (editingActivationModeRef.current === null) {
                editingActivationModeRef.current = "keyboard";
            }
        };

        const handleEditingFinishEvent = () => {
            editingActivationModeRef.current = null;
        };

        instance.on("editingStart", handleEditingStartEvent);
        instance.on("editingFinish", handleEditingFinishEvent);
        registerDispose(() => {
            instance.off("editingStart", handleEditingStartEvent);
            instance.off("editingFinish", handleEditingFinishEvent);
        });

        const shouldIgnoreTarget = (target: EventTarget | null): boolean => {
            if (!(target instanceof Element)) {
                return false;
            }

            if (target.closest(".tui-grid-layer-editing")) {
                return true;
            }

            if (target.closest(".tui-grid-filter-dropdown")) {
                return true;
            }

            if (target.closest(".tui-grid-summary-area")) {
                return true;
            }

            const tagName = target.tagName.toUpperCase();
            if (tagName === "INPUT" || tagName === "TEXTAREA" || tagName === "SELECT") {
                return true;
            }

            if (target.isContentEditable) {
                return true;
            }

            return false;
        };

        const ARROW_KEYS = new Set(["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight"]);

        const moveFocusWithArrowKey = (key: string): void => {
            const activeCell = instance.getFocusedCell();
            if (!activeCell || activeCell.rowKey === null || activeCell.columnName === null) {
                instance.finishEditing();
                return;
            }

            const rowIndex = instance.getIndexOfRow(activeCell.rowKey);
            const columnIndex = instance.getIndexOfColumn(activeCell.columnName);
            if (rowIndex < 0 || columnIndex < 0) {
                instance.finishEditing();
                return;
            }

            let totalRows = 0;
            let totalColumns = 0;

            try {
                totalRows = typeof instance.getRowCount === "function" ? instance.getRowCount() : 0;
            } catch (error) {
                void error;
                totalRows = 0;
            }

            try {
                const columns = typeof instance.getColumns === "function" ? instance.getColumns() : [];
                totalColumns = Array.isArray(columns) ? columns.length : 0;
            } catch (error) {
                void error;
                totalColumns = 0;
            }

            let nextRowIndex = rowIndex;
            let nextColumnIndex = columnIndex;

            switch (key) {
                case "ArrowUp":
                    nextRowIndex = rowIndex - 1;
                    break;
                case "ArrowDown":
                    nextRowIndex = rowIndex + 1;
                    break;
                case "ArrowLeft":
                    nextColumnIndex = columnIndex - 1;
                    break;
                case "ArrowRight":
                    nextColumnIndex = columnIndex + 1;
                    break;
                default:
                    break;
            }

            if (totalRows > 0) {
                nextRowIndex = Math.max(0, Math.min(nextRowIndex, Math.max(0, totalRows - 1)));
            } else {
                nextRowIndex = Math.max(0, nextRowIndex);
            }

            if (totalColumns > 0) {
                nextColumnIndex = Math.max(0, Math.min(nextColumnIndex, Math.max(0, totalColumns - 1)));
            } else {
                nextColumnIndex = Math.max(0, nextColumnIndex);
            }

            instance.finishEditing();

            window.requestAnimationFrame(() => {
                try {
                    instance.focusAt(nextRowIndex, nextColumnIndex, true);
                } catch (error) {
                    void error;
                    /* no-op */
                }
            });
        };

        const handleKeyDown = (event: KeyboardEvent) => {
            if (event.defaultPrevented) {
                return;
            }

            const target = event.target;
            const key = event.key;
            const isArrowKey = ARROW_KEYS.has(key);
            const shouldHandleArrowNavigation = editingActivationModeRef.current !== "mouse";

            const targetElement = target instanceof Element ? target : null;
            const isInsideEditingLayer = Boolean(targetElement && targetElement.closest(".tui-grid-layer-editing"));
            const isEditableInputTarget =
                targetElement instanceof HTMLInputElement &&
                targetElement.classList.contains("tui-grid-content-text") &&
                !targetElement.closest(".ndgw-carrier-editor");

            if (
                isArrowKey &&
                shouldHandleArrowNavigation &&
                isEditingActive() &&
                isInsideEditingLayer &&
                isEditableInputTarget
            ) {
                event.preventDefault();
                event.stopPropagation();
                moveFocusWithArrowKey(key);
                return;
            }

            if (shouldIgnoreTarget(target)) {
                return;
            }

            const isTargetInsideGrid = (() => {
                if (!(target instanceof Node)) {
                    return false;
                }
                if (target === gridElement) {
                    return true;
                }
                return gridElement.contains(target);
            })();

            let focused = instance.getFocusedCell();
            const hasGridFocus = Boolean(focused && focused.rowKey !== null && focused.columnName !== null);

            if (!isTargetInsideGrid && !hasGridFocus) {
                return;
            }

            if (!hasGridFocus) {
                try {
                    instance.activateFocus();
                } catch (error) {
                    void error;
                    /* no-op */
                }
                focused = instance.getFocusedCell();
            }

            if (isEditingActive() && isArrowKey && shouldHandleArrowNavigation) {
                event.preventDefault();
                event.stopPropagation();
                moveFocusWithArrowKey(key);
            }
        };

        gridElement.addEventListener("keydown", handleKeyDown, true);
        registerDispose(() => {
            gridElement.removeEventListener("keydown", handleKeyDown, true);
        });

        const handleDocumentMouseDown = (event: MouseEvent) => {
            const editingLayer = gridElement.querySelector(".tui-grid-layer-editing");
            if (!editingLayer) {
                return;
            }

            const target = event.target;
            if (!(target instanceof Element)) {
                return;
            }

            if (editingLayer.contains(target)) {
                return;
            }

            if (gridElement.contains(target)) {
                return;
            }

            if (target.closest(".tui-grid-editor-layer")) {
                return;
            }

            if (target.closest(".tui-calendar") || target.closest(".tui-datepicker")) {
                return;
            }

            instance.finishEditing();
        };

        document.addEventListener("mousedown", handleDocumentMouseDown, true);
        registerDispose(() => {
            document.removeEventListener("mousedown", handleDocumentMouseDown, true);
        });

        window.requestAnimationFrame(() => {
            if (typeof (instance as any)?.activateFocus === "function") {
                try {
                    instance.activateFocus();
                } catch (error) {
                    void error;
                    /* no-op */
                }
            }
        });
    }, []);

    const setupSingleGridHandlers = useCallback(
        (instance: Grid) => {
            const registerDispose = (dispose: () => void) => {
                splitSyncRef.current.disposeCallbacks.push(dispose);
            };

            const handler = (event: any) => {
                let changes: any[] = Array.isArray(event?.changes) ? event.changes : [];
                if (!changes.length) {
                    return;
                }

                let invalidPasteChanges: any[] = [];

                if (event?.origin === "paste") {
                    const { validChanges, invalidChanges } = partitionPasteChangesByValidity(instance, changes);
                    changes = validChanges;
                    invalidPasteChanges = invalidChanges;

                    if (invalidPasteChanges.length) {
                        rollbackInvalidPasteChanges(instance, invalidPasteChanges);
                    }

                    if (!changes.length) {
                        return;
                    }
                }

                const actionChanges: OnInputActionChange[] = [];
                changes.forEach(change => {
                    const { rowKey, columnName } = change;
                    if (rowKey === undefined || rowKey === null || !columnName) {
                        return;
                    }

                    const shouldSkipOnInputAction = consumeOnInputActionSuppression(rowKey, columnName);
                    const normalizedColumnCode = normalizeColumnCode(columnName);
                    const hasOnInputAction =
                        Boolean(normalizedColumnCode) && normalizedOnInputActions.has(normalizedColumnCode);

                    const previousValue = Object.prototype.hasOwnProperty.call(change, "prevValue")
                        ? change.prevValue
                        : undefined;
                    const value = extractChangeValue(change);
                    const updatedValue = updateDataRow(instance, rowKey, columnName, value);
                    const resolvedValue = updatedValue === undefined ? value : updatedValue;
                    const rowId = ensureRowIdForRowKey(instance, rowKey);

                    if (hasOnInputAction && !shouldSkipOnInputAction) {
                        actionChanges.push({
                            rowKey,
                            rowId,
                            columnName,
                            value: resolvedValue,
                            previousValue
                        });
                    }
                });

                if (event?.origin === "paste") {
                    processPasteChanges(instance, changes);
                }

                if (actionChanges.length) {
                    void executeOnInputActions(instance, actionChanges);
                }
            };

            instance.on("afterChange", handler);
            registerDispose(() => instance.off("afterChange", handler));

            const checkHandler = (event: any) => {
                const rowKey = event?.rowKey;
                enforceSingleSelection(instance, rowKey);
                executeCheckedAction();
            };
            const uncheckHandler = () => {
                executeCheckedAction();
            };
            const checkAllHandler = () => {
                enforceSingleSelection(instance, null);
                executeCheckedAction();
            };
            const uncheckAllHandler = () => {
                executeCheckedAction();
            };

            instance.on("check", checkHandler);
            instance.on("uncheck", uncheckHandler);
            instance.on("checkAll", checkAllHandler);
            instance.on("uncheckAll", uncheckAllHandler);
            registerDispose(() => instance.off("check", checkHandler));
            registerDispose(() => instance.off("uncheck", uncheckHandler));
            registerDispose(() => instance.off("checkAll", checkAllHandler));
            registerDispose(() => instance.off("uncheckAll", uncheckAllHandler));
        },
        [
            updateDataRow,
            processPasteChanges,
            enforceSingleSelection,
            executeCheckedAction,
            ensureRowIdForRowKey,
            executeOnInputActions,
            normalizedOnInputActions
        ]
    );

    const partitionColumns = useCallback(
        (sortedColumns: GridColumn[]) => {
            if (!leftColumnCodeSet) {
                return {
                    isSplit: false,
                    left: sortedColumns,
                    right: [] as GridColumn[]
                };
            }

            const left: GridColumn[] = [];
            const right: GridColumn[] = [];

            sortedColumns.forEach(column => {
                if (leftColumnCodeSet.has(column.code)) {
                    left.push(column);
                } else {
                    right.push(column);
                }
            });

            if (!left.length || !right.length) {
                return {
                    isSplit: false,
                    left: sortedColumns,
                    right: [] as GridColumn[]
                };
            }

            return {
                isSplit: true,
                left,
                right
            };
        },
        [leftColumnCodeSet]
    );

    const buildColumnsForGrid = useCallback(
        (
            allColumns: GridColumn[],
            codeListMap: Record<string, Array<{ text: string; value: string }>>,
            useFilter: boolean,
            visibleColumnCodes?: Set<string>
        ) => {
            const getDropdownListItemsFor = (
                column: GridColumn
            ): Array<{
                text: string;
                value: string;
            }> => {
                switch (column.valueType) {
                    case "Code":
                        return codeListMap[column.code] || [];
                    case "Y_N":
                        return [
                            { text: "Y", value: "Y" },
                            { text: "N", value: "N" }
                        ];
                    case "CURRENCY":
                        return currencies.map(currency => ({ text: currency, value: currency }));
                    case "SELECT_GB_FAK":
                        return SELECT_GB_FAK_LIST_ITEMS;
                    case "SELECT_UNIT_CD":
                        return SELECT_UNIT_CD_LIST_ITEMS;
                    case "TENDER_CNTR_TYPE":
                        return TENDER_CNTR_TYPE_LIST_ITEMS;
                    case "TENDER_DG":
                        return TENDER_DG_LIST_ITEMS;
                    case "TENDER_FREIGHT_TERMS":
                        return TENDER_FREIGHT_TERMS_LIST_ITEMS;
                    case "TENDER_INCOTERMS":
                        return TENDER_INCOTERMS_LIST_ITEMS;
                    case "TENDER_PRC_MODE":
                        return TENDER_PRC_MODE_LIST_ITEMS;
                    case "TENDER_ONC_MODE":
                        return TENDER_ONC_MODE_LIST_ITEMS;
                    case "TENDER_TARIFF":
                        return TENDER_TARIFF_LIST_ITEMS;
                    case "TENDER_RATE_CONDITION":
                        return TENDER_RATE_CONDITION_LIST_ITEMS;
                    case "TENDER_DIRECT_TS":
                        return TENDER_DIRECT_TS_LIST_ITEMS;
                    default:
                        return [];
                }
            };

            const createValidationFor = (column: GridColumn) => {
                if (column.valueType === "DATE") {
                    return { validatorFn: (value: unknown) => isValidDateValue(value) };
                }

                if (column.valueType === "INTEGER") {
                    return { validatorFn: (value: unknown) => isValidIntegerValue(value) };
                }

                if (column.valueType === "DECIMAL") {
                    return { validatorFn: (value: unknown) => isValidDecimalValue(value) };
                }

                const dropdownItems = getDropdownListItemsFor(column);
                if (dropdownItems.length) {
                    const allowedValues = buildAllowedDropdownValues(dropdownItems);
                    return {
                        validatorFn: (value: unknown) => {
                            if (isEmptyCellValue(value)) {
                                return true;
                            }
                            const normalized = normalizeValidationValue(value);
                            if (!normalized) {
                                return true;
                            }
                            return allowedValues.has(normalized);
                        }
                    };
                }

                return undefined;
            };

            const sortedByOrder = [...allColumns].sort((a, b) => a.order - b.order);
            const visibleConfigs: any[] = [];
            const hiddenConfigs: any[] = [];

            sortedByOrder.forEach(column => {
                const isVisibleInLayout = visibleColumnCodes ? visibleColumnCodes.has(column.code) : true;
                const isColumnVisible = isVisibleInLayout && column.visible !== false;
                const editorConfig = editorFor(column, codeListMap);

                const columnConfig: any = {
                    header: column.title,
                    name: column.code,
                    width: typeof column.width === "number" ? column.width : 130,
                    minWidth: typeof column.minWidth === "number" ? column.minWidth : 130,
                    ...(editorConfig ? { editor: editorConfig } : {})
                };

                const validation = createValidationFor(column);

                if (useFilter) {
                    columnConfig.filter = "select";
                }

                columnConfig.sortable = true;

                if (!column.editable) {
                    columnConfig.className = "ndgw-cell--read-only";
                }

                if (!isColumnVisible) {
                    columnConfig.hidden = true;
                }

                if (validation) {
                    columnConfig.validation = validation;
                }

                if (column.alignment) {
                    columnConfig.align = column.alignment;
                }

                if (column.valueType === "BIZ_MODE") {
                    columnConfig.renderer = {
                        type: BizModeRenderer,
                        bizCodes
                    };
                }

                if (column.valueType === "OPP_OWNER") {
                    columnConfig.renderer = {
                        type: OppOwnerRenderer,
                        emps
                    };
                }

                if (column.valueType === "OPP_OWNER_TEAM") {
                    columnConfig.renderer = {
                        type: OppOwnerTeamRenderer,
                        emps,
                        ownerColumnCodes: oppOwnerColumnCodes
                    };
                }

                if (column.valueType === "SELECT_GB_FAK") {
                    columnConfig.formatter = ({ value }: { value: any }) => {
                        if (value === null || value === undefined) {
                            return "";
                        }
                        const mapped = SELECT_GB_FAK_TEXT_BY_VALUE.get(value);
                        return mapped !== undefined ? mapped : String(value);
                    };
                }

                if (column.valueType === "SELECT_UNIT_CD") {
                    columnConfig.formatter = ({ value }: { value: any }) => {
                        if (value === null || value === undefined) {
                            return "";
                        }
                        const mapped = SELECT_UNIT_CD_TEXT_BY_VALUE.get(value);
                        return mapped !== undefined ? mapped : String(value);
                    };
                }

                if (isColumnVisible) {
                    visibleConfigs.push(columnConfig);
                } else {
                    hiddenConfigs.push(columnConfig);
                }
            });

            return [...visibleConfigs, ...hiddenConfigs];
        },
        [bizCodes, emps, oppOwnerColumnCodes, currencies]
    );

    type ParentReferenceField = "parentRowKey" | "parentRowId";

    type ParentResolutionStrategy = "rowId" | "rowKey" | "rowIndex";

    interface TreeIssueSample {
        index: number;
        reason: string;
        rowId?: string;
        rowKey?: string;
        referenceField?: string;
        referenceValue?: unknown;
    }

    interface TreePreparationDiagnostics {
        totalRows: number;
        rootCount: number;
        requestedParentLinks: number;
        attachedChildren: number;
        invalidParentRefs: number;
        duplicateChildren: number;
        cycleDetected: number;
        maxDepth: number;
        forcedFlat: boolean;
        parentResolution: Record<ParentResolutionStrategy, number>;
        samples: TreeIssueSample[];
    }

    interface TreePreparationResult {
        rows: Array<Record<string, any>>;
        diagnostics: TreePreparationDiagnostics;
    }

    const MAX_TREE_ISSUE_SAMPLES = 20;

    const normalizeTreeIdentifier = (value: unknown): string | null => {
        if (value === null || value === undefined) {
            return null;
        }
        if (typeof value === "string") {
            const trimmed = value.trim();
            return trimmed ? trimmed : null;
        }
        if (typeof value === "number" && Number.isFinite(value)) {
            return String(value);
        }
        return null;
    };

    const hasTreeParentReferenceValue = (value: unknown): boolean => {
        if (value === null || value === undefined) {
            return false;
        }
        if (typeof value === "string") {
            return value.trim().length > 0;
        }
        return true;
    };

    const collectParentReferences = (
        row: Record<string, any>
    ): Array<{ field: ParentReferenceField; value: unknown }> => {
        const references: Array<{ field: ParentReferenceField; value: unknown }> = [];
        if (row && Object.prototype.hasOwnProperty.call(row, "parentRowId")) {
            const value = (row as any).parentRowId;
            if (hasTreeParentReferenceValue(value)) {
                references.push({ field: "parentRowId", value });
            }
        }
        if (row && Object.prototype.hasOwnProperty.call(row, "parentRowKey")) {
            const value = (row as any).parentRowKey;
            if (hasTreeParentReferenceValue(value)) {
                references.push({ field: "parentRowKey", value });
            }
        }
        return references;
    };

    const resolveIndexFromValue = (value: unknown, length: number): number | null => {
        if (typeof value === "number" && Number.isInteger(value)) {
            return value >= 0 && value < length ? value : null;
        }
        if (typeof value === "string" && value.trim().length) {
            const parsed = Number.parseInt(value, 10);
            if (Number.isInteger(parsed) && parsed >= 0 && parsed < length) {
                return parsed;
            }
        }
        return null;
    };

    interface ParentLookupContext {
        rowIdLookup: Map<string, { row: Record<string, any>; index: number }>;
        rowKeyLookup: Map<string, { row: Record<string, any>; index: number }>;
        indexLookup: Map<number, Record<string, any>>;
        totalRows: number;
    }

    const resolveParentByStrategy = (
        strategy: ParentResolutionStrategy,
        rawValue: unknown,
        context: ParentLookupContext
    ): { row: Record<string, any>; index: number } | null => {
        switch (strategy) {
            case "rowId": {
                const normalized = normalizeTreeIdentifier(rawValue);
                if (normalized && context.rowIdLookup.has(normalized)) {
                    return context.rowIdLookup.get(normalized)!;
                }
                break;
            }
            case "rowKey": {
                const normalized = normalizeTreeIdentifier(rawValue);
                if (normalized && context.rowKeyLookup.has(normalized)) {
                    return context.rowKeyLookup.get(normalized)!;
                }
                break;
            }
            case "rowIndex": {
                const candidateIndex = resolveIndexFromValue(rawValue, context.totalRows);
                if (candidateIndex !== null && context.indexLookup.has(candidateIndex)) {
                    return { row: context.indexLookup.get(candidateIndex)!, index: candidateIndex };
                }
                break;
            }
            default:
                break;
        }
        return null;
    };

    const getResolutionOrder = (field: ParentReferenceField): ParentResolutionStrategy[] => {
        if (field === "parentRowId") {
            return ["rowId", "rowKey", "rowIndex"];
        }
        return ["rowKey", "rowIndex", "rowId"];
    };

    const assignTreeIdentity = (
        identityMap: WeakMap<Record<string, any>, string>,
        row: Record<string, any>,
        index: number
    ): string => {
        const existing = identityMap.get(row);
        if (existing) {
            return existing;
        }
        const rowIdValue = typeof row?.[ROW_ID_KEY] === "string" ? (row[ROW_ID_KEY] as string) : null;
        const rowKeyValue = normalizeTreeIdentifier((row as any)?.rowKey);
        const identity = rowIdValue ?? rowKeyValue ?? `index_${index}`;
        identityMap.set(row, identity);
        return identity;
    };

    const detectTreeCycle = (
        childId: string,
        parentId: string | null,
        parentMap: Map<string, string | null>
    ): boolean => {
        let current: string | null | undefined = parentId;
        while (current) {
            if (current === childId) {
                return true;
            }
            current = parentMap.get(current) ?? null;
        }
        return false;
    };

    const recordTreeIssue = (
        samples: TreeIssueSample[],
        row: Record<string, any>,
        index: number,
        reason: string,
        referenceField?: string,
        referenceValue?: unknown
    ): void => {
        if (samples.length >= MAX_TREE_ISSUE_SAMPLES) {
            return;
        }
        const entry: TreeIssueSample = {
            index,
            reason,
            referenceField,
            referenceValue
        };
        const rowIdValue = typeof row?.[ROW_ID_KEY] === "string" ? (row[ROW_ID_KEY] as string) : null;
        if (rowIdValue) {
            entry.rowId = rowIdValue;
        }
        const rowKeyValue = normalizeTreeIdentifier((row as any)?.rowKey);
        if (rowKeyValue) {
            entry.rowKey = rowKeyValue;
        }
        samples.push(entry);
    };

    const cleanupTreeNode = (row: Record<string, any>): void => {
        if (!row || typeof row !== "object") {
            return;
        }
        if (Array.isArray(row._children)) {
            row._children.forEach(child => cleanupTreeNode(child));
        }
        if (row._attributes && typeof row._attributes === "object" && row._attributes.tree) {
            row._attributes = { ...row._attributes };
            delete row._attributes.tree;
        }
        delete (row as any)._children;
    };

    const attachChildRow = (
        childRow: Record<string, any>,
        parentRow: Record<string, any>,
        childIdentity: string,
        parentIdentity: string,
        diagnostics: TreePreparationDiagnostics,
        depthByIdentity: Map<string, number>,
        parentByIdentity: Map<string, string | null>
    ): boolean => {
        parentRow._attributes = parentRow._attributes || {};
        const parentTreeAttributes =
            typeof parentRow._attributes.tree === "object" && parentRow._attributes.tree
                ? parentRow._attributes.tree
                : {};
        if (!Array.isArray(parentTreeAttributes.childRowKeys)) {
            parentTreeAttributes.childRowKeys = [];
        }
        parentTreeAttributes.expanded = true;
        parentRow._attributes.tree = parentTreeAttributes;

        if (!Array.isArray(parentRow._children)) {
            parentRow._children = [];
        }

        const childRowId = typeof childRow?.[ROW_ID_KEY] === "string" ? (childRow[ROW_ID_KEY] as string) : null;
        const childRowKey = normalizeTreeIdentifier((childRow as any)?.rowKey);
        const hasDuplicateChild = parentRow._children.some(existing => {
            if (!existing || typeof existing !== "object") {
                return false;
            }
            if (childRowId && typeof existing?.[ROW_ID_KEY] === "string") {
                return existing[ROW_ID_KEY] === childRowId;
            }
            if (childRowKey) {
                return normalizeTreeIdentifier((existing as any)?.rowKey) === childRowKey;
            }
            return false;
        });

        if (hasDuplicateChild) {
            diagnostics.duplicateChildren += 1;
            return false;
        }

        const childCopy: Record<string, any> = { ...childRow };
        delete childCopy.rowKey;
        delete childCopy.parentRowKey;
        delete childCopy.parentRowId;
        if ((childCopy as any)._children) {
            delete (childCopy as any)._children;
        }
        if (childCopy._attributes && typeof childCopy._attributes === "object") {
            childCopy._attributes = { ...childCopy._attributes };
            if (childCopy._attributes.tree) {
                childCopy._attributes = { ...childCopy._attributes };
                delete childCopy._attributes.tree;
            }
        }

        parentRow._children.push(childCopy);

        parentByIdentity.set(childIdentity, parentIdentity);
        const parentDepth = depthByIdentity.get(parentIdentity) ?? 1;
        const nextDepth = parentDepth + 1;
        depthByIdentity.set(childIdentity, nextDepth);
        diagnostics.maxDepth = Math.max(diagnostics.maxDepth, nextDepth);
        diagnostics.attachedChildren += 1;
        return true;
    };

    function organizePreparedData(preparedData: any): TreePreparationResult {
        if (!Array.isArray(preparedData)) {
            return {
                rows: preparedData,
                diagnostics: {
                    totalRows: Array.isArray(preparedData) ? preparedData.length : 0,
                    rootCount: Array.isArray(preparedData) ? preparedData.length : 0,
                    requestedParentLinks: 0,
                    attachedChildren: 0,
                    invalidParentRefs: 0,
                    duplicateChildren: 0,
                    cycleDetected: 0,
                    maxDepth: Array.isArray(preparedData) && preparedData.length ? 1 : 0,
                    forcedFlat: false,
                    parentResolution: { rowId: 0, rowKey: 0, rowIndex: 0 },
                    samples: []
                }
            };
        }

        const rowCount = preparedData.length;
        const diagnostics: TreePreparationDiagnostics = {
            totalRows: rowCount,
            rootCount: rowCount,
            requestedParentLinks: 0,
            attachedChildren: 0,
            invalidParentRefs: 0,
            duplicateChildren: 0,
            cycleDetected: 0,
            maxDepth: rowCount > 0 ? 1 : 0,
            forcedFlat: false,
            parentResolution: { rowId: 0, rowKey: 0, rowIndex: 0 },
            samples: []
        };

        const identityByRow = new WeakMap<Record<string, any>, string>();
        const parentByIdentity = new Map<string, string | null>();
        const depthByIdentity = new Map<string, number>();
        const rowIdLookup = new Map<string, { row: Record<string, any>; index: number }>();
        const rowKeyLookup = new Map<string, { row: Record<string, any>; index: number }>();
        const indexLookup = new Map<number, Record<string, any>>();
        const attachedIndices = new Set<number>();

        preparedData.forEach((row, index) => {
            if (!row || typeof row !== "object") {
                return;
            }
            indexLookup.set(index, row);
            const identity = assignTreeIdentity(identityByRow, row, index);
            parentByIdentity.set(identity, null);
            depthByIdentity.set(identity, 1);
            const rowIdValue = typeof row?.[ROW_ID_KEY] === "string" ? (row[ROW_ID_KEY] as string) : null;
            if (rowIdValue) {
                rowIdLookup.set(rowIdValue, { row, index });
            }
            const normalizedRowKey = normalizeTreeIdentifier((row as any)?.rowKey);
            if (normalizedRowKey) {
                rowKeyLookup.set(normalizedRowKey, { row, index });
            }
        });

        preparedData.forEach((row, index) => {
            if (!row || typeof row !== "object") {
                return;
            }
            const references = collectParentReferences(row);
            if (!references.length) {
                return;
            }

            const childIdentity = assignTreeIdentity(identityByRow, row, index);
            diagnostics.requestedParentLinks += 1;

            let resolvedParent: { row: Record<string, any>; index: number } | null = null;
            let resolutionStrategy: ParentResolutionStrategy | null = null;
            let referenceField: string | undefined;
            let referenceValue: unknown;

            for (const reference of references) {
                referenceField = reference.field;
                referenceValue = reference.value;
                const resolutionOrder = getResolutionOrder(reference.field);
                for (const strategy of resolutionOrder) {
                    const match = resolveParentByStrategy(strategy, reference.value, {
                        rowIdLookup,
                        rowKeyLookup,
                        indexLookup,
                        totalRows: rowCount
                    });
                    if (match) {
                        resolvedParent = match;
                        resolutionStrategy = strategy;
                        break;
                    }
                }
                if (resolvedParent) {
                    break;
                }
            }

            if (!resolvedParent || !resolutionStrategy) {
                diagnostics.invalidParentRefs += 1;
                recordTreeIssue(diagnostics.samples, row, index, "missing-parent", referenceField, referenceValue);
                return;
            }

            const parentIdentity = assignTreeIdentity(identityByRow, resolvedParent.row, resolvedParent.index);
            diagnostics.parentResolution[resolutionStrategy] += 1;

            if (detectTreeCycle(childIdentity, parentIdentity, parentByIdentity)) {
                diagnostics.cycleDetected += 1;
                recordTreeIssue(diagnostics.samples, row, index, "circular", referenceField, referenceValue);
                return;
            }

            if (
                !attachChildRow(
                    row,
                    resolvedParent.row,
                    childIdentity,
                    parentIdentity,
                    diagnostics,
                    depthByIdentity,
                    parentByIdentity
                )
            ) {
                recordTreeIssue(diagnostics.samples, row, index, "duplicate-child", referenceField, referenceValue);
                return;
            }

            attachedIndices.add(index);
        });

        const shouldForceFlat =
            diagnostics.cycleDetected > 0 ||
            (diagnostics.requestedParentLinks > 0 && diagnostics.attachedChildren === 0);

        const rows = shouldForceFlat
            ? preparedData.slice()
            : preparedData.filter((_, idx) => !attachedIndices.has(idx));
        diagnostics.rootCount = rows.length;
        diagnostics.forcedFlat = shouldForceFlat;

        if (shouldForceFlat) {
            rows.forEach(row => cleanupTreeNode(row));
        }

        return {
            rows,
            diagnostics
        };
    }

    const logTreeDiagnostics = (
        gridIdValue: string | undefined,
        diagnostics?: TreePreparationDiagnostics,
        extra?: { hasTreeData?: boolean }
    ) => {
        void gridIdValue;
        void extra;
        if (!diagnostics) {
            return;
        }
        const attemptedTree =
            diagnostics.requestedParentLinks > 0 || diagnostics.attachedChildren > 0 || diagnostics.forcedFlat;
        if (!attemptedTree) {
            return;
        }
    };

    const renderGrids = useCallback(
        (
            sortedColumns: GridColumn[],
            rawData: Array<Record<string, any>>,
            rowHeaders: Array<"checkbox" | "rowNum">,
            options: { useFilter: boolean }
        ) => {
            const performanceLogger = performanceLoggerRef.current;
            const { left, right, isSplit } = partitionColumns(sortedColumns);
            const baseMeta = {
                rowCount: rawData.length,
                columnCount: sortedColumns.length,
                isSplitLayout: isSplit,
                leftColumnCount: left.length,
                rightColumnCount: right.length,
                useFilter: options?.useFilter ?? false
            };

            const treePreparation = performanceLogger.measureSync<TreePreparationResult>(
                "grid.prepareData",
                () => {
                    const clonedRows = rawData.map(item => {
                        const rowCopy = { ...item };
                        recomputeTenderTeuForRow(null, rowCopy);
                        return rowCopy;
                    });
                    return organizePreparedData(
                        highlightDuplicateLane(
                            highlightAdjustNeededRows(
                                applyValidationErrorsToRows(applyOppOwnerTeamToRows(ensureRowIds(clonedRows)))
                            )
                        )
                    );
                },
                result => ({
                    ...baseMeta,
                    preparedRowCount: Array.isArray(result?.rows) ? result?.rows.length : undefined
                })
            );

            const preparedData = (treePreparation?.rows ?? []).map(row => {
                delete row.rowKey;
                delete row.parentRowKey;
                delete (row as any).parentRowId;
                return row;
            });
            const treeDiagnostics = treePreparation?.diagnostics;

            dataRef.current = preparedData;

            const hasTreeData = preparedData.some(
                row => Array.isArray((row as any)?._children) && (row as any)._children.length > 0
            );

            logTreeDiagnostics(gridId, treeDiagnostics, { hasTreeData });

            const createTreeColumnOptionsFor = (gridColumns: GridColumn[]) => {
                if (!hasTreeData) {
                    return undefined;
                }
                const preferredColumn =
                    gridColumns.find(column => column.code === RFQ_LANE_COLUMN_CODE) ?? gridColumns[0];
                if (!preferredColumn) {
                    return undefined;
                }
                const isLaneColumn = preferredColumn.code === RFQ_LANE_COLUMN_CODE;
                return {
                    name: preferredColumn.code,
                    useIcon: false,
                    useCascadingCheckbox: false,
                    indentWidth: isLaneColumn ? 24 : 0
                };
            };

            const buildComplexColumnsForGrid = (
                gridColumns: GridColumn[],
                columnConfigs: OptColumn[]
            ): Array<{ header: string; name: string; childNames: string[] }> => {
                const availableColumnNames = new Set(
                    columnConfigs
                        .filter(column => !(column as any)?.hidden)
                        .map(column => (typeof (column as any)?.name === "string" ? (column as any).name : null))
                        .filter((name): name is string => Boolean(name))
                );

                const groupedColumns = new Map<string, string[]>();
                gridColumns.forEach(column => {
                    const groupName =
                        typeof column.groupName === "string" && column.groupName.trim().length
                            ? column.groupName.trim()
                            : "";
                    if (!groupName) {
                        return;
                    }

                    const existing = groupedColumns.get(groupName) ?? [];
                    groupedColumns.set(groupName, [...existing, column.code]);
                });

                return Array.from(groupedColumns.entries())
                    .map(([groupName, childNames]) => {
                        const normalizedChildren = childNames.filter(name => availableColumnNames.has(name));
                        if (!normalizedChildren.length) {
                            return null;
                        }

                        return {
                            header: groupName,
                            name: groupName.toLowerCase().replaceAll(" ", ""),
                            childNames: normalizedChildren
                        };
                    })
                    .filter((item): item is { header: string; name: string; childNames: string[] } => Boolean(item));
            };

            const resolveHeaderHeight = (hasComplexColumns: boolean, baseHeight: number): number => {
                if (hasComplexColumns) {
                    return baseHeight;
                }

                const compactHeight = Math.round(baseHeight / 2);
                return compactHeight < MIN_HEADER_HEIGHT ? MIN_HEADER_HEIGHT : compactHeight;
            };

            const codeListMap = buildCodeListMap(sortedColumns, preparedData);
            const createColumnOptions = (gridColumns: GridColumn[]): ColumnOptions => {
                const sortedByOrder = [...gridColumns].sort((a, b) => a.order - b.order);
                let frozenCount = 0;
                for (const column of sortedByOrder) {
                    if (column.frozen) {
                        frozenCount += 1;
                    } else {
                        break;
                    }
                }

                if (frozenCount > 0) {
                    return {
                        minWidth: 200,
                        resizable: true,
                        frozenCount
                    };
                }

                return {
                    minWidth: 200,
                    resizable: true
                };
            };

            destroyGrids();

            const manualHeight = externalGridHeightRef.current;
            const effectiveGridHeight =
                typeof manualHeight === "number" && Number.isFinite(manualHeight)
                    ? manualHeight
                    : typeof resolvedGridHeight === "number"
                    ? resolvedGridHeight
                    : undefined;
            const hasEffectiveGridHeight = typeof effectiveGridHeight === "number";
            const shouldAutoSyncHeight = gridAutoHeight === "yes" && !hasEffectiveGridHeight;

            const baseConfig = {
                usageStatistics: false,
                rowHeight: DEFAULT_ROW_HEIGHT,
                heightResizable: false,
                onGridMounted,
                minBodyHeight:
                    gridAutoHeight === "yes"
                        ? (gridContainerRef.current?.clientHeight || 0) - 96
                        : hasEffectiveGridHeight
                        ? (effectiveGridHeight as number)
                        : 300,
                ...(hasEffectiveGridHeight ? { bodyHeight: effectiveGridHeight as number } : {})
            };

            const isCheckboxRowHeader = (header: OptRowHeader): boolean => {
                if (typeof header === "string") {
                    return header === "checkbox";
                }
                return header?.type === "checkbox";
            };

            const ghostCheckboxRowHeader = (header: OptRowHeader): OptRowHeader => {
                if (typeof header === "string") {
                    return {
                        type: "checkbox",
                        width: 0,
                        minWidth: 0,
                        header: "",
                        className: "ndgw-row-header--ghost-checkbox"
                    };
                }

                const existingClassName =
                    typeof header.className === "string" && header.className.length > 0 ? header.className : "";

                return {
                    ...header,
                    width: 0,
                    minWidth: 0,
                    header: "",
                    className: [existingClassName, "ndgw-row-header--ghost-checkbox"].filter(Boolean).join(" ")
                };
            };

            const rightRowHeaders: OptRowHeader[] = !isSplit
                ? rowHeaders
                : hasTreeData && rowHeaders.some(isCheckboxRowHeader)
                ? [
                      ghostCheckboxRowHeader(
                          rowHeaders.find(isCheckboxRowHeader) ?? {
                              type: "checkbox"
                          }
                      )
                  ]
                : rowHeaders.filter(header => !isCheckboxRowHeader(header));

            const instantiateGrids = () => {
                if (isSplit && leftGridRef.current && rightGridRef.current) {
                    const leftVisibleCodes = new Set(left.map(column => column.code));
                    const rightVisibleCodes = new Set(right.map(column => column.code));

                    let columns: OptColumn[] = [];

                    /**
                     * SECTION - Inline comment button
                     * @author Gyubin Lee
                     * @description only enabled when `commentAction` has available action
                     */
                    if (commentAction !== undefined) {
                        const buttonColumn: OptColumn = {
                            name: "Comment",
                            align: "center",
                            width: 35,
                            rowSpan: false,
                            minWidth: 35,
                            resizable: false,
                            formatter: () =>
                                `<span class="mx-icon-filled mx-icon-message-bubble-quotation ndgw-button" aria-hidden="true"></span>`
                        };

                        columns.push(buttonColumn);
                    }
                    // !SECTION

                    columns = [...columns, ...buildColumnsForGrid(sortedColumns, codeListMap, true, leftVisibleCodes)];

                    const rightGridColumns = buildColumnsForGrid(sortedColumns, codeListMap, true, rightVisibleCodes);
                    const enrichedRightColumns = shouldShowDetailButton
                        ? [...rightGridColumns, createDetailButtonColumn()]
                        : rightGridColumns;

                    const leftComplexColumns = buildComplexColumnsForGrid(left, columns);
                    const rightComplexColumns = buildComplexColumnsForGrid(right, enrichedRightColumns);
                    const splitHeaderHeight = resolveHeaderHeight(
                        leftComplexColumns.length > 0 || rightComplexColumns.length > 0,
                        SPLIT_HEADER_HEIGHT
                    );

                    const leftColumnOptions = createColumnOptions(left);
                    const leftInstance = new Grid({
                        ...baseConfig,
                        el: leftGridRef.current,
                        data: preparedData.map(cloneRowForGrid),
                        columns,
                        columnOptions: leftColumnOptions,
                        rowHeaders,
                        treeColumnOptions: createTreeColumnOptionsFor(left),
                        scrollY: false,
                        header: {
                            height: splitHeaderHeight,
                            complexColumns: leftComplexColumns
                        }
                    });

                    setupExcelLikeEditing(leftInstance);

                    /**
                     * Open comment section on button click
                     * @author Gyubin Lee
                     */
                    if (commentAction !== undefined) {
                        leftInstance.on("click", event => {
                            const { rowKey, columnName, targetType } = event;

                            if (targetType === "cell" && columnName === "Comment" && commentAction.canExecute) {
                                const primaryGrid = getPrimaryGrid();

                                if (!primaryGrid) {
                                    return;
                                }

                                primaryGrid?.uncheckAll();
                                primaryGrid?.check(rowKey);

                                let laneValue: unknown;
                                const leftGridAny = leftInstance as any;
                                if (typeof leftGridAny?.getRow === "function") {
                                    const clickedRow = leftGridAny.getRow(rowKey) as Record<string, any> | null;
                                    if (clickedRow) {
                                        laneValue = clickedRow[RFQ_LANE_COLUMN_CODE];
                                    }
                                }

                                if (laneValue !== undefined && laneValue !== null) {
                                    clearAdjustNeededHighlightForLane(laneValue);
                                }

                                commentAction.execute();
                            }
                        });
                    }
                    // !SECTION

                    const rightColumnOptions = createColumnOptions(right);
                    const rightInstance = new Grid({
                        ...baseConfig,
                        el: rightGridRef.current,
                        data: preparedData.map(cloneRowForGrid),
                        columns: enrichedRightColumns,
                        columnOptions: rightColumnOptions,
                        rowHeaders: rightRowHeaders,
                        treeColumnOptions: createTreeColumnOptionsFor(right),
                        header: {
                            height: splitHeaderHeight,
                            complexColumns: rightComplexColumns
                        }
                    });

                    setupExcelLikeEditing(rightInstance);
                    if (shouldShowDetailButton) {
                        const detailClickHandler = (event: any) => {
                            const { rowKey, columnName, targetType } = event;
                            if (targetType === "cell" && columnName === DETAIL_BUTTON_COLUMN_NAME) {
                                handleDetailButtonClick(rowKey, rightInstance);
                            }
                        };
                        rightInstance.on("click", detailClickHandler);
                        splitSyncRef.current.disposeCallbacks.push(() =>
                            rightInstance.off("click", detailClickHandler)
                        );
                    }

                    gridInstancesRef.current = {
                        single: null,
                        left: leftInstance,
                        right: rightInstance
                    };

                    refreshRowKeyMapForInstance(leftInstance);
                    refreshRowKeyMapForInstance(rightInstance);

                    setupSplitSynchronization(leftInstance, rightInstance, { left, right });

                    if (hasEffectiveGridHeight) {
                        applyHeightToContainers(effectiveGridHeight as number);
                    }
                } else if (gridRef.current) {
                    const singleColumnOptions = createColumnOptions(sortedColumns);
                    const singleTreeColumnOptions = createTreeColumnOptionsFor(sortedColumns);
                    const baseSingleColumns = buildColumnsForGrid(sortedColumns, codeListMap, true);
                    const singleColumnsWithDetail = shouldShowDetailButton
                        ? [...baseSingleColumns, createDetailButtonColumn()]
                        : baseSingleColumns;
                    const singleComplexColumns = buildComplexColumnsForGrid(sortedColumns, singleColumnsWithDetail);
                    const singleHeaderHeight = resolveHeaderHeight(
                        singleComplexColumns.length > 0,
                        SINGLE_HEADER_HEIGHT
                    );

                    const instance = new Grid({
                        ...baseConfig,
                        el: gridRef.current,
                        data: preparedData.map(cloneRowForGrid),
                        columns: singleColumnsWithDetail,
                        columnOptions: singleColumnOptions,
                        rowHeaders,
                        treeColumnOptions: singleTreeColumnOptions,
                        header: {
                            height: singleHeaderHeight,
                            complexColumns: singleComplexColumns
                        }
                    });

                    gridInstancesRef.current = {
                        single: instance,
                        left: null,
                        right: null
                    };

                    setupExcelLikeEditing(instance);
                    if (shouldShowDetailButton) {
                        const detailClickHandler = (event: any) => {
                            const { rowKey, columnName, targetType } = event;
                            if (targetType === "cell" && columnName === DETAIL_BUTTON_COLUMN_NAME) {
                                handleDetailButtonClick(rowKey, instance);
                            }
                        };
                        instance.on("click", detailClickHandler);
                        splitSyncRef.current.disposeCallbacks.push(() => instance.off("click", detailClickHandler));
                    }

                    refreshRowKeyMapForInstance(instance);

                    setupSingleGridHandlers(instance);

                    if (hasEffectiveGridHeight) {
                        applyHeightToContainers(effectiveGridHeight as number);
                    }
                }

                if (normalizedCheckedLaneIds.length) {
                    checkRowsByLaneIds(normalizedCheckedLaneIds, { suppressAction: true });
                }
            };

            performanceLogger.measureSync(
                isSplit ? "grid.instantiate.split" : "grid.instantiate.single",
                instantiateGrids,
                () => ({
                    ...baseMeta,
                    preparedRowCount: preparedData.length,
                    hasTreeData,
                    rowHeaderCount: rowHeaders.length
                })
            );

            if (shouldAutoSyncHeight) {
                scheduleAutoHeightSync();
            }
        },
        [
            partitionColumns,
            ensureRowIds,
            applyOppOwnerTeamToRows,
            applyValidationErrorsToRows,
            highlightAdjustNeededRows,
            clearAdjustNeededHighlightForLane,
            highlightDuplicateLane,
            recomputeTenderTeuForRow,
            buildColumnsForGrid,
            destroyGrids,
            onGridMounted,
            refreshRowKeyMapForInstance,
            setupSplitSynchronization,
            setupSingleGridHandlers,
            setupExcelLikeEditing,
            resolvedGridHeight,
            applyHeightToContainers,
            gridAutoHeight,
            scheduleAutoHeightSync,
            checkRowsByLaneIds,
            normalizedCheckedLaneIds,
            gridId,
            shouldShowDetailButton,
            handleDetailButtonClick
        ]
    );

    const renderGridsRef = useRef(renderGrids);
    useEffect(() => {
        renderGridsRef.current = renderGrids;
    }, [renderGrids]);

    const ensureEmployeesForRowsRef = useRef(ensureEmployeesForRows);
    useEffect(() => {
        ensureEmployeesForRowsRef.current = ensureEmployeesForRows;
    }, [ensureEmployeesForRows]);

    const addRow = useCallback(() => {
        if (!columns.length) {
            return;
        }

        const newRow: Record<string, any> = { [ROW_ID_KEY]: generateRowId(), UniqueRowValue: generateRowId() };
        columns.forEach(column => {
            newRow[column.code] = null;
        });

        if (oppOwnerTeamColumnCodes.length) {
            const teamValue = computeOppOwnerTeamValue(newRow);
            oppOwnerTeamColumnCodes.forEach(code => {
                newRow[code] = teamValue;
            });
        }

        dataRef.current = [...dataRef.current, newRow];
        resetAllGrids();
    }, [columns, generateRowId, resetAllGrids, oppOwnerTeamColumnCodes, computeOppOwnerTeamValue]);

    const getAllData = useCallback((): Array<Record<string, any>> => {
        const flattened: Array<Record<string, any>> = [];

        const collectRows = (row: Record<string, any> | undefined | null) => {
            if (!row || typeof row !== "object") {
                return;
            }

            if (!row.UniqueRowValue) {
                return;
            }

            flattened.push(sanitizeRowForExternal(row));

            const children = (row as { _children?: Array<Record<string, any>> })?._children;
            if (Array.isArray(children) && children.length) {
                children.forEach(child => collectRows(child));
            }
        };

        dataRef.current.forEach(row => collectRows(row));

        return flattened;
    }, [sanitizeRowForExternal]);

    const getUniqueKey = (uniqueNum: number): string => {
        return `${uniqueValue?.value}_${uniqueNum}`;
    };

    const collectCheckedRowContext = useCallback((): {
        rowIds: Set<string>;
        fallbacks: Map<string, Record<string, any>>;
    } => {
        const { single, left, right } = gridInstancesRef.current;
        const candidates: Array<Grid | null> = single ? [single] : [left, right];
        const rowIds = new Set<string>();
        const fallbacks = new Map<string, Record<string, any>>();

        candidates.forEach(grid => {
            if (!grid || typeof (grid as any).getCheckedRows !== "function") {
                return;
            }
            const checkedRows = (grid as any).getCheckedRows() as Array<Record<string, any>>;
            checkedRows.forEach(row => {
                const rowKey = (row as any)?.rowKey;
                let rowId: string | null = null;
                if (rowKey !== undefined && rowKey !== null) {
                    rowId = ensureRowIdForRowKey(grid, rowKey, row);
                } else if (typeof row?.[ROW_ID_KEY] === "string") {
                    rowId = row[ROW_ID_KEY] as string;
                }

                if (!rowId) {
                    return;
                }

                rowIds.add(rowId);
                fallbacks.set(rowId, row);
            });
        });

        return { rowIds, fallbacks };
    }, [ensureRowIdForRowKey]);

    const getCheckedData = useCallback((): Array<Record<string, any>> => {
        const data = getAllData();
        const grids = getActiveGrids();
        const checkGrid = grids[0];
        const results: any[] = [];
        const pushedUniqueRowValues: string[] = [];

        checkGrid.getCheckedRows().forEach(rowItem => {
            const findedData = data.find(item => item.UniqueRowValue === rowItem.UniqueRowValue);

            if (findedData && !pushedUniqueRowValues.includes(findedData.UniqueRowValue)) {
                results.push(findedData);
                pushedUniqueRowValues.push(findedData.UniqueRowValue);
            }
        });

        return results;
    }, [getAllData, ensureRowIdForRowKey]);

    const getCheckedLaneIds = useCallback((): string => {
        const { rowIds, fallbacks } = collectCheckedRowContext();
        if (!rowIds.size) {
            return "";
        }

        const dataById = new Map<string, Record<string, any>>();
        dataRef.current.forEach(row => {
            const rowId = typeof row?.[ROW_ID_KEY] === "string" ? (row[ROW_ID_KEY] as string) : null;
            if (rowId) {
                dataById.set(rowId, row);
            }
        });

        const laneIdSet = new Set<string>();
        rowIds.forEach(rowId => {
            const source = dataById.get(rowId) ?? fallbacks.get(rowId);
            const rawLaneValue = source?.[RFQ_LANE_COLUMN_CODE];
            const laneValue = rawLaneValue === null || rawLaneValue === undefined ? "" : String(rawLaneValue).trim();
            if (laneValue) {
                laneIdSet.add(laneValue);
            }
        });

        return Array.from(laneIdSet).join(",");
    }, [collectCheckedRowContext]);

    const deleteRows = useCallback(() => {
        const grid = getPrimaryGrid();
        if (!grid) {
            return;
        }

        const checkedRows = grid.getCheckedRows();
        if (!checkedRows.length) {
            return;
        }

        const rowIdsToRemove = new Set<string>();

        checkedRows.forEach(row => {
            const rowId = row[ROW_ID_KEY];
            if (typeof row.dataGuid === "string") {
                setDeleteGuids(prevGuids => [...prevGuids, row.dataGuid as string]);
            }
            if (rowId) {
                rowIdsToRemove.add(rowId as string);
            }
        });

        if (!rowIdsToRemove.size) {
            return;
        }

        dataRef.current = dataRef.current.filter(row => !rowIdsToRemove.has(row[ROW_ID_KEY] as string));
        resetAllGrids();
        getActiveGrids().forEach(instance => {
            if (typeof (instance as any).uncheckAll === "function") {
                instance.uncheckAll();
            }
        });
    }, [getPrimaryGrid, resetAllGrids, getActiveGrids]);

    const removeCheckedRows = useCallback(() => {
        const activeGrids = getActiveGrids();
        if (!activeGrids.length) {
            return;
        }

        const { rowIds, fallbacks } = collectCheckedRowContext();
        if (!rowIds.size) {
            return;
        }

        const deleteGuidSet = new Set<string>();
        rowIds.forEach(rowId => {
            const source =
                dataRef.current.find(row => row[ROW_ID_KEY] === rowId) ??
                fallbacks.get(rowId) ??
                ({} as Record<string, any>);
            const guid = source?.dataGuid;
            if (typeof guid === "string") {
                deleteGuidSet.add(guid);
            }
        });

        activeGrids.forEach(grid => {
            const gridAny = grid as any;
            if (typeof gridAny.removeCheckedRows === "function") {
                try {
                    gridAny.removeCheckedRows();
                } catch (error) {
                    void error;
                }
            }
        });

        const pruneRows = (rows: Array<Record<string, any>>): Array<Record<string, any>> => {
            const nextRows: Array<Record<string, any>> = [];

            rows.forEach(row => {
                if (!row) {
                    return;
                }

                const rawRowId = row[ROW_ID_KEY];
                const rowId = typeof rawRowId === "string" && rawRowId.length ? (rawRowId as string) : null;

                if (rowId && rowIds.has(rowId)) {
                    return;
                }

                const children = (row as { _children?: Array<Record<string, any>> })?._children;
                if (Array.isArray(children) && children.length) {
                    const prunedChildren = pruneRows(children);
                    const childrenChanged =
                        prunedChildren.length !== children.length ||
                        prunedChildren.some((child, index) => child !== children[index]);

                    if (childrenChanged) {
                        const rowCopy = { ...row };
                        if (prunedChildren.length) {
                            rowCopy._children = prunedChildren;
                        } else {
                            delete (rowCopy as any)._children;
                        }
                        nextRows.push(rowCopy);
                        return;
                    }
                }

                nextRows.push(row);
            });

            return nextRows;
        };

        dataRef.current = pruneRows(dataRef.current);

        if (deleteGuidSet.size) {
            setDeleteGuids(prev => {
                const next = new Set(prev);
                deleteGuidSet.forEach(guid => next.add(guid));
                return Array.from(next);
            });
        }

        activeGrids.forEach(instance => refreshRowKeyMapForInstance(instance));
        executeCheckedAction();
    }, [collectCheckedRowContext, getActiveGrids, refreshRowKeyMapForInstance, setDeleteGuids, executeCheckedAction]);

    const copyRows = useCallback(() => {
        const grid = getPrimaryGrid();
        if (!grid) {
            return;
        }

        const checkedRows = grid.getCheckedRows();
        if (!checkedRows.length) {
            return;
        }

        const newRows: Array<Record<string, any>> = [];

        checkedRows.forEach(row => {
            const sourceId = row[ROW_ID_KEY] as string | undefined;
            const source = sourceId ? dataRef.current.find(item => item[ROW_ID_KEY] === sourceId) : undefined;

            const base = source ? { ...source } : { ...row };

            columns.forEach(column => {
                if (!(column.code in base)) {
                    base[column.code] = null;
                }
            });

            delete base.dataGuid;
            base[ROW_ID_KEY] = generateRowId();
            newRows.push(base);
        });

        if (!newRows.length) {
            return;
        }

        dataRef.current = [...dataRef.current, ...newRows];
        resetAllGrids();
        getActiveGrids().forEach(instance => {
            if (typeof (instance as any).uncheckAll === "function") {
                instance.uncheckAll();
            }
        });
    }, [getPrimaryGrid, columns, generateRowId, resetAllGrids, getActiveGrids]);

    const checkAllRows = useCallback(() => {
        const grid = getPrimaryGrid();
        if (!grid) {
            return;
        }

        if (isSingleSelectionEnabled) {
            const firstRow = grid.getRowAt?.(0) as { rowKey: number | string } | undefined;
            if (firstRow) {
                enforceSingleSelection(grid, firstRow.rowKey);
            } else {
                enforceSingleSelection(grid, null);
            }
            return;
        }

        const gridAny = grid as any;
        if (typeof gridAny.checkAll === "function") {
            gridAny.checkAll();
        }
    }, [getPrimaryGrid, isSingleSelectionEnabled, enforceSingleSelection]);

    const validateCheckedRows = useCallback((): boolean => {
        const primaryGrid = getPrimaryGrid();
        if (!primaryGrid) {
            clearInlineValidationHighlights();
            return true;
        }

        const requiredColumns = columns.filter(
            column => column.visible && typeof column.title === "string" && column.title.includes("*")
        );

        if (!requiredColumns.length) {
            clearInlineValidationHighlights();
            return true;
        }

        const checkedRows = primaryGrid.getCheckedRows();
        if (!checkedRows.length) {
            clearInlineValidationHighlights();
            return true;
        }

        clearInlineValidationHighlights();

        const grids = getActiveGrids();
        if (!grids.length) {
            return true;
        }

        const dataRowLookup = new Map<string, Record<string, any>>();
        dataRef.current.forEach(row => {
            const rowIdValue = row?.[ROW_ID_KEY];
            if (typeof rowIdValue === "string" && rowIdValue.trim().length > 0) {
                dataRowLookup.set(rowIdValue, row);
            }
        });

        const columnLookup = new Map<Grid, Set<string>>();
        grids.forEach(instance => {
            if (!instance) {
                return;
            }
            const rawColumns = typeof (instance as any).getColumns === "function" ? (instance as any).getColumns() : [];
            const columnSet = new Set<string>();
            rawColumns.forEach((column: any) => {
                if (column?.name) {
                    columnSet.add(column.name);
                }
            });
            columnLookup.set(instance, columnSet);
        });

        const requiredCodes = requiredColumns.map(column => column.code);
        let isValid = true;

        checkedRows.forEach((row: Record<string, any>) => {
            let rowId =
                typeof row?.[ROW_ID_KEY] === "string" && row[ROW_ID_KEY] ? (row[ROW_ID_KEY] as string) : undefined;

            const candidateRowKey =
                (row as any)?.rowKey !== undefined && (row as any)?.rowKey !== null
                    ? (row as any).rowKey
                    : (row as any)?._attributes?.rowKey;

            if (!rowId && candidateRowKey !== undefined && candidateRowKey !== null) {
                rowId = ensureRowIdForRowKey(primaryGrid, candidateRowKey, row);
            }

            if (!rowId) {
                return;
            }

            const dataRow = dataRowLookup.get(rowId);

            requiredCodes.forEach(columnCode => {
                let rawValue = dataRow ? dataRow[columnCode] : undefined;
                if (rawValue === undefined) {
                    rawValue = row[columnCode];
                }
                const isMissing =
                    rawValue === null ||
                    rawValue === undefined ||
                    (typeof rawValue === "string" && rawValue.trim().length === 0);

                if (!isMissing) {
                    return;
                }

                isValid = false;

                let trackedColumns = inlineRequiredHighlightsRef.current.get(rowId);
                if (!trackedColumns) {
                    trackedColumns = new Set<string>();
                    inlineRequiredHighlightsRef.current.set(rowId, trackedColumns);
                }
                trackedColumns.add(columnCode);

                grids.forEach(instance => {
                    if (!instance) {
                        return;
                    }
                    const columnSet = columnLookup.get(instance);
                    if (!columnSet || !columnSet.has(columnCode)) {
                        return;
                    }
                    const rowInfo = findRowInfoInInstance(instance, rowId as string);
                    if (!rowInfo) {
                        return;
                    }
                    if (typeof (instance as any).addCellClassName === "function") {
                        try {
                            (instance as any).addCellClassName(rowInfo.rowKey, columnCode, VALIDATION_ERROR_CLASS);
                        } catch (error) {
                            void error;
                            /* no-op */
                        }
                    }
                });
            });
        });

        return isValid;
    }, [
        getPrimaryGrid,
        clearInlineValidationHighlights,
        columns,
        getActiveGrids,
        findRowInfoInInstance,
        ensureRowIdForRowKey
    ]);

    const hideUncheckedRows = useCallback(() => {
        const primaryGrid = getPrimaryGrid();
        const grids = getActiveGrids();

        if (!primaryGrid || !grids.length) {
            return;
        }

        const primaryGridAny = primaryGrid as any;
        const totalRows =
            typeof primaryGridAny.getRowCount === "function" ? (primaryGridAny.getRowCount() as number) : 0;

        if (!totalRows) {
            return;
        }

        const checkedRowKeys: Array<number | string> =
            typeof primaryGridAny.getCheckedRowKeys === "function"
                ? (primaryGridAny.getCheckedRowKeys() as Array<number | string>)
                : [];
        const checkedKeySet = new Set<number | string>(checkedRowKeys);

        for (let index = 0; index < totalRows; index += 1) {
            const primaryRow = primaryGridAny.getRowAt?.(index) as {
                rowKey?: number | string;
                _attributes?: any;
            } | null;
            if (!primaryRow) {
                continue;
            }

            const primaryRowKey = primaryRow?.rowKey;
            if (primaryRowKey === undefined || primaryRowKey === null) {
                continue;
            }

            const isChecked =
                typeof primaryRow?._attributes?.checked === "boolean"
                    ? Boolean(primaryRow._attributes.checked)
                    : checkedKeySet.has(primaryRowKey);

            grids.forEach(instance => {
                if (!instance || typeof (instance as any).getRowAt !== "function") {
                    return;
                }

                const targetRow = (instance as any).getRowAt(index) as { rowKey?: number | string } | null;
                if (!targetRow) {
                    return;
                }

                const targetRowKey = targetRow?.rowKey;
                if (targetRowKey === undefined || targetRowKey === null) {
                    return;
                }

                const gridAny = instance as any;
                try {
                    if (isChecked) {
                        if (typeof gridAny.enableRow === "function") {
                            gridAny.enableRow(targetRowKey, true);
                        }
                    } else {
                        if (typeof gridAny.disableRow === "function") {
                            gridAny.disableRow(targetRowKey, true);
                        }
                    }
                } catch (error) {
                    void error;
                }
            });
        }
    }, [getPrimaryGrid, getActiveGrids]);

    useEffect(() => {
        progressIdRef.current = window.mx.ui.showProgress("", false);

        let isCancelled = false;

        async function fetchJson<T>(url: string): Promise<T> {
            const response = await fetch(url, {
                method: "GET",
                headers: {
                    Accept: "application/json"
                },
                credentials: "same-origin"
            });

            if (!response.ok) {
                throw new Error(`Request to ${url} failed with status ${response.status}`);
            }

            return (await response.json()) as T;
        }

        const loadReferenceData = async () => {
            const performanceLogger = performanceLoggerRef.current;
            let bizCount = 0;
            let currencyCount = 0;
            try {
                await performanceLogger.measureAsync(
                    "referenceData.load",
                    async () => {
                        const [bizPayload, currencyPayload] = await Promise.all([
                            fetchJson<unknown>("/api/v1/biz_code"),
                            fetchJson<unknown>("/api/v1/currency")
                        ]);

                        if (isCancelled) {
                            return;
                        }

                        const bizCodeList = extractArrayFromPayload<Record<string, string | undefined>>(bizPayload)
                            .map(item => {
                                const dtl_cd = pickFirstString(item.dtl_cd, item.dtlCd, item.code);
                                const dtl_cd_nm = pickFirstString(item.dtl_cd_nm, item.dtlCdNm, item.name, item.label);
                                return dtl_cd && dtl_cd_nm ? { dtl_cd, dtl_cd_nm } : undefined;
                            })
                            .filter((item): item is { dtl_cd: string; dtl_cd_nm: string } => Boolean(item));
                        bizCount = bizCodeList.length;

                        const currencyList = extractArrayFromPayload<string | Record<string, string | undefined>>(
                            currencyPayload
                        )
                            .map(item => {
                                if (typeof item === "string") {
                                    return item;
                                }
                                if (item && typeof item === "object") {
                                    return (
                                        pickFirstString(
                                            item.code as string | undefined,
                                            item.value as string | undefined,
                                            item.DTL_CD_NM as string | undefined,
                                            item.dtl_cd_nm as string | undefined,
                                            item.name as string | undefined
                                        ) ?? ""
                                    );
                                }
                                return "";
                            })
                            .filter(currency => Boolean(currency)) as string[];
                        currencyCount = currencyList.length;

                        setBizCodes(bizCodeList);
                        setEmps([]);
                        setCurrencies(currencyList);
                    },
                    () => ({
                        bizCount,
                        currencyCount
                    })
                );
            } catch (error) {
                void error;
                if (progressIdRef.current) {
                    window.mx.ui.hideProgress(progressIdRef.current);
                    progressIdRef.current = null;
                }
            }
        };

        loadReferenceData();

        return () => {
            isCancelled = true;
        };
    }, []);

    const getRowAndColumn = useCallback((rowIdx: number, columnName: string) => {
        const row = dataRef.current[rowIdx];
        if (!row) {
            return undefined;
        }
        return row[columnName];
    }, []);

    const excelExport = async () => {
        const performanceLogger = performanceLoggerRef.current;
        let columnCount = 0;
        let exportRowCount = 0;
        let hiddenColumnCount = 0;
        await performanceLogger.measureAsync(
            "excel.export",
            async () => {
                const normalizedColumnCodeMap = new Map<string, string>();
                columns.forEach(column => {
                    const normalized = normalizeColumnCode(column.code);
                    if (normalized && !normalizedColumnCodeMap.has(normalized)) {
                        normalizedColumnCodeMap.set(normalized, column.code);
                    }
                });

                const activeGrids = getActiveGrids();
                const hiddenColumnCodes = new Set<string>(hiddenColumnCodesRef.current);

                activeGrids.forEach((grid, gridIndex) => {
                    const gridAny = grid as any;
                    if (typeof gridAny?.getColumns !== "function") {
                        return;
                    }

                    try {
                        const gridColumns = gridAny.getColumns();
                        if (!Array.isArray(gridColumns)) {
                            return;
                        }

                        gridColumns.forEach((gridColumn: any) => {
                            if (!gridColumn || !gridColumn.hidden) {
                                return;
                            }

                            const candidateCode =
                                (typeof gridColumn.name === "string" && gridColumn.name) ||
                                (typeof gridColumn.columnName === "string" && gridColumn.columnName) ||
                                (typeof gridColumn.code === "string" && gridColumn.code) ||
                                "";

                            if (!candidateCode) {
                                return;
                            }

                            const normalizedCandidate = normalizeColumnCode(candidateCode);
                            if (!normalizedCandidate) {
                                return;
                            }

                            const canonicalCode = normalizedColumnCodeMap.get(normalizedCandidate);
                            if (!canonicalCode) {
                                return;
                            }

                            if (!shouldApplyColumnToggle(grid, canonicalCode)) {
                                return;
                            }

                            hiddenColumnCodes.add(normalizedCandidate);
                        });
                    } catch (error) {
                        void error;
                    }
                });
                hiddenColumnCount = hiddenColumnCodes.size;

                const visibleColumns = columns
                    .filter(column => {
                        if (!column.visible) {
                            return false;
                        }
                        const normalizedCode = normalizeColumnCode(column.code);
                        if (!normalizedCode) {
                            return true;
                        }
                        return !hiddenColumnCodes.has(normalizedCode);
                    })
                    .sort((a, b) => a.order - b.order);
                columnCount = visibleColumns.length;

                if (!visibleColumns.length) {
                    return;
                }
                const headers = visibleColumns.map(item => {
                    return item.title;
                });

                const mergedRowMap = new Map<string, Record<string, any>>();
                const orderedRowIds: string[] = [];
                const orderedRowIdSet = new Set<string>();
                const rowsWithoutId: Array<Record<string, any>> = [];

                const mergeRowData = (row: Record<string, any> | undefined) => {
                    if (!row) {
                        return;
                    }
                    const rowIdValue = row[ROW_ID_KEY];
                    const sanitizedRow = stripInternalFields(row);

                    if (typeof rowIdValue === "string" && rowIdValue.length > 0) {
                        const rowId = rowIdValue;
                        const existing = mergedRowMap.get(rowId);
                        if (existing) {
                            Object.assign(existing, sanitizedRow);
                        } else {
                            mergedRowMap.set(rowId, sanitizedRow);
                        }

                        if (!orderedRowIdSet.has(rowId)) {
                            orderedRowIds.push(rowId);
                            orderedRowIdSet.add(rowId);
                        }
                    } else {
                        rowsWithoutId.push(sanitizedRow);
                    }
                };

                dataRef.current.forEach(item => {
                    mergeRowData(item);
                });

                activeGrids.forEach(grid => {
                    const gridAny = grid as any;
                    const gridData =
                        typeof gridAny.getData === "function" ? (gridAny.getData() as Array<Record<string, any>>) : [];
                    if (!Array.isArray(gridData)) {
                        return;
                    }

                    gridData.forEach(row => {
                        mergeRowData(row as Record<string, any>);
                    });
                });

                const exportRows: Array<Record<string, any>> = [];

                orderedRowIds.forEach(rowId => {
                    const rowData = mergedRowMap.get(rowId);
                    if (rowData) {
                        exportRows.push(rowData);
                    }
                });

                mergedRowMap.forEach((rowData, rowId) => {
                    if (!orderedRowIdSet.has(rowId)) {
                        exportRows.push(rowData);
                    }
                });

                if (rowsWithoutId.length) {
                    exportRows.push(...rowsWithoutId);
                }
                exportRowCount = exportRows.length;

                try {
                    const wb = new Excel.Workbook();
                    const sheet = wb.addWorksheet("sheet1");
                    const headerRow = sheet.addRow(headers);

                    headerRow.height = 30;
                    headerRow.eachCell(cell => {
                        cell.fill = {
                            type: "pattern",
                            pattern: "solid",
                            fgColor: { argb: "ffebebeb" }
                        };
                        cell.border = {
                            bottom: { style: "thin", color: { argb: "-100000f" } },
                            right: { style: "thin", color: { argb: "-100000f" } }
                        };
                        cell.font = {
                            name: "Arial",
                            size: 12,
                            bold: true,
                            color: { argb: "ff252525" }
                        };
                        cell.alignment = {
                            vertical: "middle",
                            horizontal: "center",
                            wrapText: true
                        };
                    });

                    exportRows.forEach(rowData => {
                        const row = visibleColumns.map(column => {
                            const value = rowData[column.code];
                            return value ?? "";
                        });
                        const appendRow = sheet.addRow(row);

                        appendRow.eachCell(cell => {
                            cell.fill = {
                                type: "pattern",
                                pattern: "solid",
                                fgColor: { argb: "ffffffff" }
                            };
                            cell.border = {
                                bottom: { style: "thin", color: { argb: "-100000f" } },
                                right: { style: "thin", color: { argb: "-100000f" } }
                            };
                            cell.font = {
                                name: "Arial",
                                size: 10,
                                color: { argb: "ff252525" }
                            };
                            cell.alignment = {
                                vertical: "middle",
                                horizontal: "center",
                                wrapText: true
                            };
                        });
                    });

                    const fileData = await wb.xlsx.writeBuffer();
                    const blob = new Blob([fileData], {
                        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    });
                    const url = window.URL.createObjectURL(blob);
                    const anchor = document.createElement("a");

                    anchor.href = url;

                    const today = new Date();
                    const formatDate = today.toISOString().slice(0, 10).replace(/-/g, "");

                    anchor.download = `${columnTypeEnum}_${columnNameEnum}_${formatDate}.xlsx`;
                    anchor.click();
                    window.URL.revokeObjectURL(url);
                } catch (error) {
                    void error;
                }
            },
            () => ({
                columnCount,
                exportRowCount,
                hiddenColumnCount
            })
        );
    };

    const excelUpload = useCallback(() => {
        const performanceLogger = performanceLoggerRef.current;
        const visibleColumns = columns.filter(column => column.visible).sort((a, b) => a.order - b.order);

        if (!visibleColumns.length) {
            return;
        }

        const rowHeaders: OptRowHeader[] = [];
        if (showRowCheck === "yes") {
            rowHeaders.push("checkbox");
        }
        if (showRowNumber === "yes") {
            rowHeaders.push("rowNum");
        }

        const fileInput = document.createElement("input");
        fileInput.type = "file";
        fileInput.accept = ".xlsx,.xlsm";
        fileInput.multiple = false;

        const handleChange = async () => {
            fileInput.removeEventListener("change", handleChange);
            const file = fileInput.files?.[0];
            fileInput.value = "";
            if (!file) {
                return;
            }

            const mxUi = window.mx?.ui;
            let progressId: number | null = null;

            if (mxUi && typeof mxUi.showProgress === "function") {
                progressId = mxUi.showProgress("Uploading Excel...", true);
            }

            let totalRowCountMeta = 0;
            let workerCountMeta = 0;
            let parsedRowCountMeta = 0;
            let detectedColumnCount = 0;

            const runUpload = async () => {
                const workbook = await performanceLogger.measureAsync(
                    "excel.upload.loadWorkbook",
                    async () => {
                        const buffer = await file.arrayBuffer();
                        const wb = new Excel.Workbook();
                        await wb.xlsx.load(buffer);
                        return wb;
                    },
                    wb => ({
                        sheetCount: wb?.worksheets?.length ?? 0,
                        fileSize: file.size
                    })
                );

                const worksheet = workbook.worksheets[0];

                if (!worksheet) {
                    throw new Error("No worksheet found in the uploaded Excel file.");
                }

                const headerRow = worksheet.getRow(1);
                if (!headerRow || headerRow.actualCellCount === 0) {
                    throw new Error("The Excel header row is empty.");
                }

                const titleMap = new Map<string, GridColumn>();
                visibleColumns.forEach(column => {
                    titleMap.set(column.title.trim().toLowerCase(), column);
                });

                const columnCodeToIndex = new Map<string, number>();
                performanceLogger.measureSync(
                    "excel.upload.mapHeaders",
                    () => {
                        headerRow.eachCell({ includeEmpty: false }, (cell, colNumber) => {
                            const rawHeaderValue = cell?.value;
                            const headerText = (
                                cell?.text ?? (typeof rawHeaderValue === "string" ? rawHeaderValue : "")
                            ).trim();
                            if (!headerText) {
                                return;
                            }
                            const matchedColumn = titleMap.get(headerText.toLowerCase());
                            if (matchedColumn) {
                                columnCodeToIndex.set(matchedColumn.code, colNumber);
                            }
                        });
                    },
                    () => ({
                        detectedColumnCount: columnCodeToIndex.size,
                        visibleColumnCount: visibleColumns.length
                    })
                );
                detectedColumnCount = columnCodeToIndex.size;

                if (!columnCodeToIndex.size) {
                    throw new Error("The Excel header does not match any grid columns.");
                }

                const parseCellValue = (column: GridColumn, cell: any): any => {
                    if (!cell) {
                        return null;
                    }

                    const rawValue = cell.value;
                    let value: any = null;

                    if (rawValue === null || rawValue === undefined || rawValue === "") {
                        value = null;
                    } else if (rawValue instanceof Date) {
                        value = rawValue.toISOString().slice(0, 10);
                    } else if (typeof rawValue === "object") {
                        if (rawValue && Object.prototype.hasOwnProperty.call(rawValue, "result")) {
                            value = (rawValue as { result?: unknown }).result ?? null;
                        } else if (rawValue && Object.prototype.hasOwnProperty.call(rawValue, "text")) {
                            value = (rawValue as { text?: string }).text ?? null;
                        } else if (typeof cell.text === "string" && cell.text.length) {
                            value = cell.text;
                        } else {
                            value = null;
                        }
                    } else {
                        value = rawValue;
                    }

                    if (value === null || value === undefined) {
                        return null;
                    }

                    if (typeof value === "string") {
                        const trimmed = value.trim();
                        value = trimmed.length ? trimmed : null;
                    }

                    if (value === null) {
                        return null;
                    }

                    if (column.valueType === "INTEGER" || column.valueType === "DECIMAL") {
                        if (typeof value === "string") {
                            const parsed = Number(value);
                            if (!Number.isNaN(parsed)) {
                                value = parsed;
                            } else {
                                value = null;
                            }
                        }
                        if (typeof value === "number" && column.valueType === "INTEGER") {
                            value = Math.trunc(value);
                        }
                    } else if (column.valueType === "Y_N" && typeof value === "string") {
                        const normalized = value.toUpperCase();
                        if (normalized === "Y" || normalized === "N") {
                            value = normalized;
                        }
                    }

                    return value;
                };

                const totalRowCount = Math.max(0, (worksheet.actualRowCount ?? 0) - 1);
                totalRowCountMeta = totalRowCount;
                const maxRowNumber = worksheet.rowCount;
                const bufferSize = Math.max(maxRowNumber - 1, 0);
                const rowBuffer: Array<Record<string, any> | undefined> = new Array(bufferSize);

                const baseConcurrency =
                    typeof navigator !== "undefined" &&
                    typeof navigator.hardwareConcurrency === "number" &&
                    navigator.hardwareConcurrency > 0
                        ? Math.max(1, Math.floor(navigator.hardwareConcurrency / 2))
                        : 4;
                const workerCount = Math.max(
                    1,
                    Math.min(8, totalRowCount > 0 ? Math.min(baseConcurrency, totalRowCount) : baseConcurrency)
                );
                workerCountMeta = workerCount;
                const yieldEvery = 250;

                let completedCount = 0;
                let nextRowNumber = 2;

                const takeNextRowNumber = (): number | null => {
                    if (nextRowNumber > maxRowNumber) {
                        return null;
                    }
                    const current = nextRowNumber;
                    nextRowNumber += 1;
                    return current;
                };

                const processRow = (row: any): Record<string, any> | null => {
                    let hasValue = false;
                    const normalizedRow: Record<string, any> = {};

                    columns.forEach(column => {
                        const columnIndex = columnCodeToIndex.get(column.code);
                        const cell = columnIndex !== undefined ? row.getCell(columnIndex) : undefined;
                        const value = columnIndex !== undefined ? parseCellValue(column, cell) : null;

                        if (value !== null && value !== undefined && value !== "") {
                            hasValue = true;
                        }

                        normalizedRow[column.code] = value;
                    });

                    if (!hasValue) {
                        return null;
                    }

                    normalizedRow[ROW_ID_KEY] = generateRowId();
                    return normalizedRow;
                };

                const maybeLogProgress = () => {
                    if (!totalRowCount) {
                        return;
                    }
                };

                await performanceLogger.measureAsync(
                    "excel.upload.processRows",
                    async () => {
                        const workers = Array.from({ length: workerCount }, async () => {
                            let iterations = 0;
                            while (true) {
                                const rowNumber = takeNextRowNumber();
                                if (rowNumber === null) {
                                    break;
                                }

                                const row = worksheet.getRow(rowNumber);
                                const normalizedRow = processRow(row);

                                if (normalizedRow) {
                                    const index = rowNumber - 2;
                                    if (index >= 0 && index < rowBuffer.length) {
                                        rowBuffer[index] = normalizedRow;
                                    } else {
                                        rowBuffer.push(normalizedRow);
                                    }
                                    completedCount += 1;
                                    maybeLogProgress();
                                }

                                iterations += 1;
                                if (iterations % yieldEvery === 0) {
                                    await new Promise<void>(resolve => setTimeout(resolve, 0));
                                }
                            }
                        });

                        await Promise.all(workers);
                    },
                    () => ({
                        totalRowCount,
                        workerCount,
                        processedRowCount: completedCount
                    })
                );
                parsedRowCountMeta = completedCount;

                const normalizedRows = performanceLogger.measureSync(
                    "excel.upload.normalizeRows",
                    () => rowBuffer.filter((row): row is Record<string, any> => Boolean(row)),
                    result => ({
                        normalizedRowCount: result.length
                    })
                );

                parsedRowCountMeta = normalizedRows.length;

                const existingGuids = dataRef.current
                    .map(row => row?.dataGuid)
                    .filter((guid): guid is string => typeof guid === "string" && guid.trim().length > 0);

                if (existingGuids.length) {
                    setDeleteGuids(prev => {
                        const next = new Set(prev);
                        existingGuids.forEach(guid => next.add(guid));
                        return Array.from(next);
                    });
                }

                const ensureEmployees = ensureEmployeesForRowsRef.current;
                const renderGrid = renderGridsRef.current;

                if (!ensureEmployees || !renderGrid) {
                    return;
                }

                await ensureEmployees(normalizedRows);

                renderGrid(visibleColumns, normalizedRows, rowHeaders, { useFilter: false });
            };

            try {
                await performanceLogger.measureAsync("excel.upload.total", runUpload, () => ({
                    detectedColumnCount,
                    totalRowCount: totalRowCountMeta,
                    workerCount: workerCountMeta,
                    parsedRowCount: parsedRowCountMeta,
                    visibleColumnCount: visibleColumns.length
                }));
            } catch (error) {
                void error;
                const message = error instanceof Error ? error.message : "Excel upload failed.";
                if (window.mx?.ui?.error) {
                    window.mx.ui.error(message);
                } else {
                    alert(message);
                }
            } finally {
                if (window.mx?.ui?.hideProgress && progressId !== null) {
                    window.mx.ui.hideProgress(progressId);
                }
            }
        };
        fileInput.addEventListener("change", handleChange);
        fileInput.click();
    }, [columns, showRowCheck, showRowNumber, setDeleteGuids]);

    function buildCodeListMap(sortedColumns: GridColumn[], data: any[]) {
        const map: Record<string, Array<{ text: string; value: string }>> = {};
        sortedColumns.forEach(col => {
            if (col.valueType === "Code") {
                const set = new Set<string>();
                data.forEach(row => {
                    const v = row?.[col.code];
                    if (v !== null && v !== undefined && String(v).trim() !== "") {
                        set.add(String(v));
                    }
                });
                map[col.code] = Array.from(set).map(v => ({ text: v, value: v }));
            }
        });
        return map;
    }

    const [carrierMasterList, setCarrierMasterList] = useState<Array<{ text: string; value: string }>>([]);

    useEffect(() => {
        if (!loaded) return;

        const hasTenderCarrier = columns.some(c => c.valueType === "TENDER_CARRIER");
        if (!hasTenderCarrier) return;

        window.mx.data.get({
            xpath: "//Tariff.LocalTariffCarrierMaster",
            callback: (objs: any[]) => {
                const items = (objs ?? [])
                    .map(o => {
                        const name = String(o?._jsonData?.attributes.CarrierName.value ?? "").trim();
                        // const scac = String(o?._jsonData?.attributes.SCAC.value ?? "").trim();
                        if (!name) return null;
                        return { text: name, value: name };
                    })
                    .filter(Boolean) as Array<{ text: string; value: string }>;

                setCarrierMasterList(items);
            },
            error: e => {
                console.error(e);
            }
        });
    }, [loaded, columns]);

    const editorFor = useCallback(
        (col: GridColumn, codeListMap: Record<string, Array<{ text: string; value: string }>>) => {
            if (!col.editable) {
                return undefined;
            }

            if (col.valueType === "Code") {
                return { type: "select", options: { listItems: codeListMap[col.code] || [] } };
            }
            if (col.valueType === "DATE") {
                // return CustomDateEditor;
                return { type: "datePicker", options: { format: "yyyy-MM-dd", timepicker: false } };
            }
            if (col.valueType === "DECIMAL") {
                return CustomNumberEditor;
            }
            if (col.valueType === "INTEGER") {
                return CustomIntegerEditor;
            }
            if (col.valueType === "Y_N") {
                return {
                    type: "select",
                    options: {
                        listItems: [
                            { text: "Y", value: "Y" },
                            { text: "N", value: "N" }
                        ]
                    }
                };
            }
            if (col.valueType === "CURRENCY") {
                return {
                    type: "select",
                    options: {
                        listItems: currencies.map(currency => {
                            return {
                                text: currency,
                                value: currency
                            };
                        })
                    }
                };
            }
            if (col.valueType === "SELECT_GB_FAK") {
                return {
                    type: "select",
                    options: {
                        listItems: SELECT_GB_FAK_LIST_ITEMS.map(item => ({ ...item }))
                    }
                };
            }
            if (col.valueType === "SELECT_UNIT_CD") {
                return {
                    type: "select",
                    options: {
                        listItems: SELECT_UNIT_CD_LIST_ITEMS.map(item => ({ ...item }))
                    }
                };
            }
            if (col.valueType === "TENDER_CNTR_TYPE") {
                return {
                    type: "select",
                    options: {
                        listItems: TENDER_CNTR_TYPE_LIST_ITEMS.map(item => ({ ...item }))
                    }
                };
            }
            if (col.valueType === "TENDER_DG") {
                return {
                    type: "select",
                    options: {
                        listItems: TENDER_DG_LIST_ITEMS.map(item => ({ ...item }))
                    }
                };
            }
            if (col.valueType === "TENDER_FREIGHT_TERMS") {
                return {
                    type: "select",
                    options: {
                        listItems: TENDER_FREIGHT_TERMS_LIST_ITEMS.map(item => ({ ...item }))
                    }
                };
            }
            if (col.valueType === "TENDER_INCOTERMS") {
                return {
                    type: "select",
                    options: {
                        listItems: TENDER_INCOTERMS_LIST_ITEMS.map(item => ({ ...item }))
                    }
                };
            }
            if (col.valueType === "TENDER_PRC_MODE") {
                return {
                    type: "select",
                    options: {
                        listItems: TENDER_PRC_MODE_LIST_ITEMS.map(item => ({ ...item }))
                    }
                };
            }
            if (col.valueType === "TENDER_ONC_MODE") {
                return {
                    type: "select",
                    options: {
                        listItems: TENDER_ONC_MODE_LIST_ITEMS.map(item => ({ ...item }))
                    }
                };
            }
            if (col.valueType === "TENDER_TARIFF") {
                return {
                    type: "select",
                    options: {
                        listItems: TENDER_TARIFF_LIST_ITEMS.map(item => ({ ...item }))
                    }
                };
            }
            if (col.valueType === "TENDER_RATE_CONDITION") {
                return {
                    type: "select",
                    options: {
                        listItems: TENDER_RATE_CONDITION_LIST_ITEMS.map(item => ({ ...item }))
                    }
                };
            }
            if (col.valueType === "TENDER_DIRECT_TS") {
                return {
                    type: "select",
                    options: {
                        listItems: TENDER_DIRECT_TS_LIST_ITEMS.map(item => ({ ...item }))
                    }
                };
            }
            if (col.valueType === "CARRIER_NAME") {
                return undefined;
            }
            if (col.valueType === "CARRIER_CODE") {
                const apiPath = "/api/v1/carrier";
                return {
                    type: CarrierCodeSearchEditor,
                    options: {
                        rowIdKey: ROW_ID_KEY,
                        apiPath,
                        onCarrierSelected: handleCarrierSelection
                    }
                } as any;
            }
            // if (col.valueType === "TENDER_CARRIER") {
            //     const apiPath = "/api/v0/carrier";
            //     return {
            //         type: CarrierCodeSearchEditor,
            //         options: {
            //             rowIdKey: ROW_ID_KEY,
            //             apiPath,
            //             onCarrierSelected: handleCarrierNameValueSelection,
            //             selectedValueField: "name"
            //         }
            //     } as any;
            // }
            if (col.valueType === "TENDER_CARRIER") {
                // window.mx.data.get({
                //     xpath: "//Tariff.LocalTariffCarrierMaster",
                //     callback: (carriers) => {
                //         console.warn(carriers);
                //     },
                //     error: (e) => console.error(e)
                // });

                return {
                    type: "select",
                    options: {
                        listItems: carrierMasterList.map(item => ({ ...item }))
                    }
                } as any;
            }
            return CustomTextEditor;
        },
        [currencies, handleCarrierSelection, handleCarrierNameValueSelection]
    );

    const refreshData = useCallback(() => {
        const visibleColumns = columns.filter(column => column.visible).sort((a, b) => a.order - b.order);
        const performanceLogger = performanceLoggerRef.current;

        if (!visibleColumns.length) {
            destroyGrids();
            return;
        }

        const rowHeaders: Array<"checkbox" | "rowNum"> = [];

        if (showRowCheck === "yes") {
            rowHeaders.push("checkbox");
        }
        if (showRowNumber === "yes") {
            rowHeaders.push("rowNum");
        }

        const ensureAllColumns = (row: Record<string, any>) => {
            const filledRow: Record<string, any> = { ...row };
            visibleColumns.forEach(column => {
                if (!(column.code in filledRow)) {
                    filledRow[column.code] = null;
                }
            });
            return filledRow;
        };

        const render = async (rows: Array<Record<string, any>>, useFilter: boolean) => {
            renderRequestIdRef.current += 1;
            const requestId = renderRequestIdRef.current;
            const ensureEmployees = ensureEmployeesForRowsRef.current;
            const renderGrid = renderGridsRef.current;

            if (!ensureEmployees || !renderGrid) {
                return;
            }

            const baseMeta = {
                rowCount: rows.length,
                visibleColumnCount: visibleColumns.length,
                useFilter,
                requestId
            };

            const executePipeline = async () => {
                try {
                    const processedRows = await performanceLogger.measureAsync(
                        "renderPipeline.applyCpsCodes",
                        () => applyCpsCodeValues(rows, visibleColumns),
                        () => baseMeta
                    );

                    if (renderRequestIdRef.current !== requestId) {
                        return;
                    }

                    const normalizedRows = performanceLogger.measureSync(
                        "renderPipeline.ensureColumns",
                        () => (processedRows ?? rows).map(ensureAllColumns),
                        result => ({
                            ...baseMeta,
                            normalizedRowCount: Array.isArray(result) ? result.length : undefined
                        })
                    );

                    await performanceLogger.measureAsync(
                        "renderPipeline.ensureEmployees",
                        () => ensureEmployees(normalizedRows),
                        () => ({
                            ...baseMeta,
                            normalizedRowCount: normalizedRows.length
                        })
                    );

                    if (renderRequestIdRef.current !== requestId) {
                        return;
                    }

                    performanceLogger.measureSync(
                        "renderPipeline.renderGrid",
                        () => renderGrid(visibleColumns, normalizedRows, rowHeaders, { useFilter }),
                        () => ({
                            ...baseMeta,
                            normalizedRowCount: normalizedRows.length
                        })
                    );
                } catch (error) {
                    void error;

                    if (renderRequestIdRef.current !== requestId) {
                        return;
                    }

                    const normalizedRows = performanceLogger.measureSync(
                        "renderPipeline.ensureColumnsFallback",
                        () => rows.map(ensureAllColumns),
                        result => ({
                            ...baseMeta,
                            normalizedRowCount: Array.isArray(result) ? result.length : undefined,
                            fallback: true
                        })
                    );

                    await performanceLogger.measureAsync(
                        "renderPipeline.ensureEmployeesFallback",
                        () => ensureEmployees(normalizedRows),
                        () => ({
                            ...baseMeta,
                            normalizedRowCount: normalizedRows.length,
                            fallback: true
                        })
                    );

                    if (renderRequestIdRef.current !== requestId) {
                        return;
                    }

                    performanceLogger.measureSync(
                        "renderPipeline.renderGridFallback",
                        () => renderGrid(visibleColumns, normalizedRows, rowHeaders, { useFilter }),
                        () => ({
                            ...baseMeta,
                            normalizedRowCount: normalizedRows.length,
                            fallback: true
                        })
                    );
                }
            };

            await performanceLogger.measureAsync("renderPipeline.total", executePipeline, () => baseMeta);
        };

        const dataListStatus = dataList?.status;

        if (dataList && dataListStatus === ValueStatus.Available && dataList.items) {
            const datas = dataList.items.map(item => {
                return {
                    id: item.id,
                    Data: Data?.get(item),
                    UniqueRowValue: UniqueRowValue?.get(item),
                    DataId: DataId?.get(item)
                };
            });

            const parsedRows = performanceLogger.measureSync(
                "refreshData.parseData",
                () => {
                    const mappedData = datas.map(object => {
                        const jsonString = object.Data?.value as string;
                        const parsedData: Record<string, any> = jsonString ? JSON.parse(jsonString) : {};

                        return {
                            ...(stripUnderscoreKeysDeep(parsedData) as Record<string, any>),
                            dataGuid: object.id,
                            UniqueRowValue: object.UniqueRowValue?.value,
                            dataId: object.DataId?.value?.toNumber()
                        };
                    });
                    let rows = [...mappedData];
                    const excludeUniqueRowValues = [];

                    for (let i = 0; i < rows.length; i++) {
                        const row = rows[i];

                        if (row.parentUniqueRowValue) {
                            const parentRowIdx = rows.findIndex(
                                item => item.UniqueRowValue === row.parentUniqueRowValue
                            );

                            if (parentRowIdx !== -1) {
                                rows[parentRowIdx]._children = rows[parentRowIdx]._children || [];
                                rows[parentRowIdx]._children.push(row);
                                excludeUniqueRowValues.push(row.UniqueRowValue);
                            }
                        }
                    }

                    rows = [...rows.filter(row => !excludeUniqueRowValues.includes(row.UniqueRowValue))];

                    return rows;
                },
                result => ({
                    sourceCount: datas.length,
                    rowCount: Array.isArray(result) ? result.length : undefined,
                    visibleColumnCount: visibleColumns.length
                })
            );

            void render(parsedRows, false);
        } else if (dataListStatus === ValueStatus.Loading) {
            return;
        } else if (
            groupGuid &&
            (!dataList || dataListStatus === ValueStatus.Unavailable || dataListStatus === undefined)
        ) {
            const xpath = `//ColumnManagement.Data[( ColumnManagement.Data_ColumnGroup = ${groupGuid} )]`;

            window.mx.data.get({
                xpath,
                callback: objects => {
                    const parsedRows = performanceLogger.measureSync(
                        "refreshData.parseDataFromMx",
                        () =>
                            objects.map(object => {
                                const jsonString = object.get("Data") as string;
                                const parsedData: Record<string, any> = jsonString ? JSON.parse(jsonString) : {};

                                return {
                                    ...(stripUnderscoreKeysDeep(parsedData) as Record<string, any>),
                                    dataGuid: object.getGuid(),
                                    dataId: object.get("DataId") as number
                                };
                            }),
                        result => ({
                            sourceCount: objects.length,
                            rowCount: Array.isArray(result) ? result.length : undefined,
                            visibleColumnCount: visibleColumns.length,
                            useFilter: true
                        })
                    );

                    void render(parsedRows, true);
                }
            });
        } else {
            destroyGrids();
        }
    }, [
        columns,
        destroyGrids,
        showRowCheck,
        showRowNumber,
        dataList,
        Data,
        UniqueRowValue,
        groupGuid,
        applyCpsCodeValues
    ]);

    useEffect(() => {
        return () => {
            if (gridId) {
                delete window.pantosGrid[gridId];
            }
        };
    }, [gridId]);

    useEffect(() => {
        let isCancelled = false;

        if (columnNameEnum && columnTypeEnum && bizCodes.length && currencies.length) {
            setGroupGuid("");
            setColumns([]);

            const targetColumnName = columnNameEnum;
            const isTenderImport = columnTypeEnum === "TENDER_IMPORT";
            const isTenderImportV2 = columnTypeEnum === "TENDER_IMPORT_V2";
            const typeCodesToTry: string[] = (() => {
                if (isTenderImport) {
                    return ["TENDER", "TENDER_IMPORT"];
                }

                if (isTenderImportV2) {
                    return ["TENDER_IMPORT_V2", "TENDER_IMPORT", "TENDER"];
                }

                return [columnTypeEnum];
            })();

            const attemptFetch = (index: number): void => {
                const typeCode = typeCodesToTry[index];

                if (!typeCode) {
                    if (!isCancelled) {
                        setGroupGuid("");
                        setColumns([]);
                    }
                    return;
                }

                const xpathGroup = `//ColumnManagement.ColumnGroup[( Name = '${targetColumnName}' and TypeCode = '${typeCode}' )]`;

                window.mx.data.get({
                    xpath: xpathGroup,
                    filter: {
                        sort: [["GroupId", "desc"]],
                        offset: 0,
                        amount: 1
                    },
                    callback: objects => {
                        if (isCancelled) {
                            return;
                        }

                        if (!objects.length) {
                            attemptFetch(index + 1);
                            return;
                        }

                        const columnGroup = objects[0];
                        const groupGuid = columnGroup.getGuid();
                        const xpathColumns = `//ColumnManagement.Column[( ColumnManagement.Column_ColumnGroup = ${groupGuid} )]`;

                        window.mx.data.get({
                            xpath: xpathColumns,
                            callback: columnObjects => {
                                if (isCancelled) {
                                    return;
                                }

                                if (!columnObjects.length) {
                                    attemptFetch(index + 1);
                                    return;
                                }

                                const mappedColumns = columnObjects.map(mapColumnObjectToGridColumn);
                                const applyColumns = (columnsToApply: GridColumn[]) => {
                                    if (isCancelled) {
                                        return;
                                    }

                                    const normalizedByType =
                                        columnTypeEnum === "TENDERV2"
                                            ? normalizeTenderV2TargetPriceColumns(columnsToApply)
                                            : columnsToApply;

                                    const normalizedColumnsForReadOnly = normalizedByType.map(column => {
                                        const initialEditable = getColumnInitialEditable(column);
                                        const desiredEditable = resolveEditableForColumn(column, initialEditable);

                                        if (
                                            column.editable === desiredEditable &&
                                            column.initialEditable === initialEditable
                                        ) {
                                            return column;
                                        }

                                        return {
                                            ...column,
                                            editable: desiredEditable,
                                            initialEditable
                                        };
                                    });

                                    const autoSizedColumns = normalizedColumnsForReadOnly.map(column => {
                                        const autoWidth = getAutoWidthForColumn(column);
                                        const normalizedMinWidth =
                                            typeof column.minWidth === "number" && Number.isFinite(column.minWidth)
                                                ? column.minWidth
                                                : DEFAULT_COLUMN_MIN_WIDTH;

                                        return {
                                            ...column,
                                            width: autoWidth,
                                            minWidth: normalizedMinWidth
                                        };
                                    });

                                    setGroupGuid(groupGuid);
                                    setColumns(autoSizedColumns);
                                };

                                if (isTenderImportV2) {
                                    fetchTenderV2RequestInformationColumns()
                                        .then(requestInfoColumns => {
                                            if (isCancelled) {
                                                return;
                                            }

                                            const normalizedColumns = buildTenderImportColumns(
                                                [],
                                                targetColumnName,
                                                requestInfoColumns
                                            );

                                            applyColumns(normalizedColumns);
                                        })
                                        .catch(() => {
                                            if (isCancelled) {
                                                return;
                                            }

                                            const normalizedColumns = buildTenderImportColumns(
                                                mappedColumns,
                                                targetColumnName
                                            );
                                            applyColumns(normalizedColumns);
                                        });
                                    return;
                                }

                                const normalizedColumns = isTenderImport
                                    ? buildTenderImportColumns(mappedColumns, targetColumnName)
                                    : mappedColumns;

                                applyColumns(normalizedColumns);
                            }
                        });
                    }
                });
            };

            attemptFetch(0);
        } else {
            setGroupGuid("");
            setColumns([]);
        }

        return () => {
            isCancelled = true;
        };
    }, [bizCodes, currencies, columnNameEnum, columnTypeEnum, isGridReadOnly]);

    useEffect(() => {
        if (!columns.length) {
            destroyGrids();
            return;
        }

        Grid.applyTheme("default", {
            selection: { background: "#4daaf9", border: "#004082" },
            cell: {
                normal: { background: "#f8f8f8", border: "#e0e0e0", showVerticalBorder: true },
                header: { background: "#eee", border: "#ccc", showVerticalBorder: true },
                rowHeader: { border: "#ccc", showVerticalBorder: true },
                editable: { background: "#fefefe" },
                selectedHeader: { background: "#d8d8d8" },
                focused: { border: "#418ed4" },
                disabled: { text: "#b0b0b0" }
            }
        });

        refreshData();

        return () => {
            destroyGrids();
        };
    }, [columns, destroyGrids, refreshData]);

    // ------------------- Add Lane 자동채번 로직 ---------------------------------
    const RFQ_LANID_KEY = "RFQ_LANID";
    const LANE_PREFIX = "LANE_";
    const LANE_PAD = 5;

    const padLeft = (num: number, size: number) => String(num).padStart(size, "0");

    const parseLaneNo = (v: any) => {
        if (typeof v !== "string") return null;
        const m = v.match(/^LANE_(\d+)$/);
        if (!m) return null;
        return Number(m[1]);
    };

    const computeNextLaneId = useCallback(() => {
        const rows: any[] = dataRef.current ?? [];

        let max = 0;
        for (const r of rows) {
            const n = parseLaneNo(r?.[RFQ_LANID_KEY]);
            if (n != null && n > max) max = n;
        }

        return `${LANE_PREFIX}${padLeft(max + 1, LANE_PAD)}`;
    }, []);

    const createRowWithAutoLaneId = useCallback(() => {
        if (!columns.length) return null;

        const newRow: Record<string, any> = {
            [ROW_ID_KEY]: generateRowId(),
            UniqueRowValue: generateRowId()
        };

        columns.forEach(col => {
            newRow[col.code] = null;
        });

        newRow[RFQ_LANID_KEY] = computeNextLaneId();

        if (oppOwnerTeamColumnCodes.length) {
            const teamValue = computeOppOwnerTeamValue(newRow);
            oppOwnerTeamColumnCodes.forEach(code => {
                newRow[code] = teamValue;
            });
        }

        return newRow;
    }, [columns, generateRowId, computeNextLaneId, oppOwnerTeamColumnCodes, computeOppOwnerTeamValue]);

    const appendRowWithAutoLaneId = useCallback(
        (gridId: string) => {
            const row = createRowWithAutoLaneId(gridId);
            if (!row) return;

            dataRef.current = [...dataRef.current, row];
            resetAllGrids();
        },
        [createRowWithAutoLaneId, resetAllGrids]
    );

    //--------------------------------------------

    useEffect(() => {
        if (!gridId) {
            return;
        }

        if (!window.pantosGrid) {
            window.pantosGrid = {} as any;
        }

        if (!window.pantosGrid[gridId]) {
            window.pantosGrid[gridId] = {};
        }

        const api = window.pantosGrid[gridId];

        api.addRow = addRow;
        api.getAllData = getAllData;
        api.getColumnNameEnum = () => columnNameEnum;
        api.getColumnTypeEnum = () => columnTypeEnum;
        api.refreshData = refreshData;
        api.deleteRows = deleteRows;
        api.removeCheckedRows = removeCheckedRows;
        api.copyRows = copyRows;
        api.getCheckedData = getCheckedData;
        api.getCheckedLaneIds = getCheckedLaneIds;
        api.excelExport = excelExport;
        api.excelUpload = excelUpload;
        api.getUniqueKey = getUniqueKey;
        api.getRowAndColumn = getRowAndColumn;
        api.hideColumnsByCode = hideColumnsByCode;
        api.showColumnsByCode = showColumnsByCode;
        api.blockEditColumnsByCode = blockEditColumnsByCode;
        api.allowEditColumnsByCode = allowEditColumnsByCode;
        api.blockEditAllColumns = blockEditAllColumns;
        api.allowEditAllColumns = allowEditAllColumns;
        api.validateCheckedRows = validateCheckedRows;
        api.allCheck = checkAllRows;
        api.hideUncheckedRows = hideUncheckedRows;
        api.setGridHeight = setGridHeight;
        api.checkRowsByLaneIds = (value: LaneIdInput, options?: CheckRowsByLaneIdsOptions) =>
            checkRowsByLaneIds(value, options);
        api.checkRowByLaneId = checkRowByLaneId;
        api.performance = {
            enable: () => performanceLoggerRef.current.enable(),
            disable: () => performanceLoggerRef.current.disable(),
            isEnabled: () => performanceLoggerRef.current.isEnabled(),
            reset: () => performanceLoggerRef.current.reset(),
            print: () => performanceLoggerRef.current.print(),
            getEntries: () => performanceLoggerRef.current.getEntries()
        };
        api.addRowWithAutoLaneId = () => appendRowWithAutoLaneId(gridId);

        return () => {
            if (window?.pantosGrid?.[gridId]) {
                delete window.pantosGrid[gridId].addRow;
                delete window.pantosGrid[gridId].getAllData;
                delete window.pantosGrid[gridId].getColumnNameEnum;
                delete window.pantosGrid[gridId].getColumnTypeEnum;
                delete window.pantosGrid[gridId].refreshData;
                delete window.pantosGrid[gridId].deleteRows;
                delete window.pantosGrid[gridId].removeCheckedRows;
                delete window.pantosGrid[gridId].copyRows;
                delete window.pantosGrid[gridId].getCheckedData;
                delete window.pantosGrid[gridId].getCheckedLaneIds;
                delete window.pantosGrid[gridId].excelExport;
                delete window.pantosGrid[gridId].excelUpload;
                delete window.pantosGrid[gridId].getUniqueKey;
                delete window.pantosGrid[gridId].getRowAndColumn;
                delete window.pantosGrid[gridId].hideColumnsByCode;
                delete window.pantosGrid[gridId].showColumnsByCode;
                delete window.pantosGrid[gridId].blockEditColumnsByCode;
                delete window.pantosGrid[gridId].allowEditColumnsByCode;
                delete window.pantosGrid[gridId].blockEditAllColumns;
                delete window.pantosGrid[gridId].allowEditAllColumns;
                delete window.pantosGrid[gridId].validateCheckedRows;
                delete window.pantosGrid[gridId].allCheck;
                delete window.pantosGrid[gridId].hideUncheckedRows;
                delete window.pantosGrid[gridId].setGridHeight;
                delete window.pantosGrid[gridId].checkRowsByLaneIds;
                delete window.pantosGrid[gridId].checkRowByLaneId;
                delete window.pantosGrid[gridId].performance;
                delete window.pantosGrid[gridId].addRowWithAutoLaneId;
            }
        };
    }, [
        gridId,
        addRow,
        getAllData,
        columnNameEnum,
        columnTypeEnum,
        refreshData,
        deleteRows,
        removeCheckedRows,
        copyRows,
        getCheckedData,
        getCheckedLaneIds,
        excelExport,
        excelUpload,
        getUniqueKey,
        getRowAndColumn,
        hideColumnsByCode,
        showColumnsByCode,
        blockEditColumnsByCode,
        allowEditColumnsByCode,
        blockEditAllColumns,
        allowEditAllColumns,
        validateCheckedRows,
        checkAllRows,
        hideUncheckedRows,
        setGridHeight,
        checkRowsByLaneIds,
        checkRowByLaneId,
        appendRowWithAutoLaneId
    ]);

    useEffect(() => {
        if (gridId) {
            if (!window.pantosGrid[gridId]) {
                window.pantosGrid[gridId] = {};
            }

            if (loaded) {
                window.pantosGrid[gridId].getLoaded = () => {
                    return true;
                };
            } else {
                window.pantosGrid[gridId].getLoaded = () => {
                    return false;
                };
            }
        }
    }, [gridId, loaded]);

    useEffect(() => {
        if (gridId && loaded) {
            window.pantosGrid[gridId].getDeleteGuids = () => {
                return deleteGuids;
            };
        }

        return () => {
            if (window?.pantosGrid[gridId]?.getDeleteGuids) {
                delete window.pantosGrid[gridId].getDeleteGuids;
            }
        };
    }, [loaded, deleteGuids, gridId]);

    return (
        <div
            ref={gridContainerRef}
            className="new-data-grid-widget"
            style={gridAutoHeight === "yes" ? { height: "100%" } : {}}
        >
            {columnNameEnum &&
                columnTypeEnum &&
                (shouldRenderSplitLayout ? (
                    <div
                        id={`pantos-grid-${gridId}`}
                        className="ndgw-split-grid"
                        style={gridAutoHeight === "yes" ? { height: "100%" } : {}}
                    >
                        <div className="ndgw-grid-pane ndgw-grid-pane--left" ref={leftGridRef}></div>
                        <div className="ndgw-grid-pane ndgw-grid-pane--right" ref={rightGridRef}></div>
                    </div>
                ) : (
                    <div id={`pantos-grid-${gridId}`} ref={gridRef}></div>
                ))}
        </div>
    );
};
