class OppOwnerRenderer {
    el: HTMLParagraphElement;

    constructor(props) {
        const el = document.createElement("p");

        this.el = el;
        this.el.style.textAlign = "center";
        this.render(props);
    }

    getElement() {
        return this.el;
    }

    render(props) {
        const { emps } = props.columnInfo.renderer;
        const emp = emps.find(item => item.EMPNO === props.value);

        this.el.innerText = emp ? emp.EMP_NM : props.value;
    }
}

class OppOwnerTeamRenderer {
    el: HTMLParagraphElement;

    constructor(props) {
        const el = document.createElement("p");

        this.el = el;
        this.el.style.textAlign = "center";
        this.render(props);
    }

    getElement() {
        return this.el;
    }

    render(props) {
        const { emps, ownerColumnCodes } = props.columnInfo.renderer;
        const row = props.grid?.getRow(props.rowKey);
        let ownerValue = "";

        if (row && Array.isArray(ownerColumnCodes)) {
            for (const code of ownerColumnCodes) {
                const candidate = row?.[code];
                const normalized = candidate === null || candidate === undefined ? "" : String(candidate).trim();
                if (normalized) {
                    ownerValue = normalized;
                    break;
                }
            }
        }

        if (!ownerValue && typeof props.value === "string") {
            ownerValue = props.value.trim();
        }

        const emp = emps.find(item => item.EMPNO === ownerValue);
        this.el.innerText = emp ? emp.ACCTG_DEPT_NM : "";
    }
}

export { OppOwnerRenderer, OppOwnerTeamRenderer };
