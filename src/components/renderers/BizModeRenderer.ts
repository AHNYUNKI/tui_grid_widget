class BizModeRenderer {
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
        const { bizCodes } = props.columnInfo.renderer;
        const bizMode = bizCodes.find(item => item.dtl_cd === props.value);

        this.el.innerText = bizMode ? bizMode.dtl_cd_nm : props.value;
    }
}

export default BizModeRenderer;
