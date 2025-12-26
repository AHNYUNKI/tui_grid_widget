import { ReactElement, createElement } from "react";

import "./ui/NewDataGridWidget.css";
import { NewDataGridWidgetComponent } from "./components/NewDataGridWidgetComponent";
import { NewDataGridWidgetContainerProps } from "typings/NewDataGridWidgetProps";

export function NewDataGridWidget(props: NewDataGridWidgetContainerProps): ReactElement {
    if (!window.pantosGrid) {
        window.pantosGrid = {};
    }

    const element = <NewDataGridWidgetComponent {...props} />;

    return element;
}
