import { CellValue } from "tui-grid";
import { NewDataGridWidgetContainerProps } from "typings/NewDataGridWidgetProps";

export interface GridPerformanceEntry {
    label: string;
    duration: number;
    timestamp: number;
    meta?: Record<string, unknown>;
}

export interface GridPerformanceControls {
    enable(): void;
    disable(): void;
    isEnabled(): boolean;
    reset(): void;
    print(): void;
    getEntries(): GridPerformanceEntry[];
}

export interface GridBridge {
    getLoaded?: (gridId: string) => void;
    addRow?: () => void;
    getAllData?: () => Array<Record<string, any>>;
    getColumnNameEnum?: () => NewDataGridWidgetContainerProps["columnNameEnum"];
    getColumnTypeEnum?: () => NewDataGridWidgetContainerProps["columnTypeEnum"];
    refreshData?: () => void;
    deleteRows?: () => void;
    removeCheckedRows?: () => void;
    getDeleteGuids?: () => string[];
    copyRows?: () => void;
    getCheckedData?: () => Array<Record<string, any>>;
    excelExport?: () => void;
    getUniqueKey?: (uniqueNum: number) => string;
    getRowAndColumn?: (rowIdx: number, columnName: string) => CellValue;
    hideColumnsByCode?: (columnCodes: string[]) => void;
    showColumnsByCode?: (columnCodes: string[]) => void;
    blockEditColumnsByCode?: (columnCodes: string[]) => void;
    allowEditColumnsByCode?: (columnCodes: string[]) => void;
    blockEditAllColumns?: () => void;
    allowEditAllColumns?: () => void;
    validateCheckedRows?: () => boolean;
    allCheck?: () => void;
    hideUncheckedRows?: () => void;
    setGridHeight?: (height: number | string) => void;
    performance?: GridPerformanceControls;
    getCheckedLaneIds?: () => string;
    checkRowsByLaneIds?: (
        laneIds: string | string[] | Set<string>,
        options?: {
            suppressAction?: boolean;
            clearExisting?: boolean;
        }
    ) => {
        requested: number;
        matched: number;
    };
    checkRowByLaneId?: (laneId: string) => boolean;
    addRowWithAutoLaneId?: () => void;
}

declare global {
    interface Window {
        pantosGrid: Record<string, GridBridge>;
    }
}
