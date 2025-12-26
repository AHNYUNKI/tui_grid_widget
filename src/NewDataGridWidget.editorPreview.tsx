import { ReactElement, createElement } from "react";

export function preview(): ReactElement {
    return <div className="new-data-grid-sample">Data Grid Widget</div>;
}

export function getPreviewCss(): string {
    return require("./ui/NewDataGridWidget.css");
}
