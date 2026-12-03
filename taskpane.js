let buffer = "";
let target = null;
let mode = null;

Office.onReady(async (info) => {

    if (info.host !== Office.HostType.Excel) {
        return;
    }

    setStatus("Excel接続完了");

    bindButtons();

    try {
        await refreshSelection();
    } catch (e) {
        console.error(e);
        setStatus("初期化エラー", true);
    }

    // 1秒ごとに監視
    setInterval(async () => {

        try {
            await refreshSelection();
        }
        catch (e) {
            console.error(e);
        }

    }, 1000);

});

function bindButtons() {

    document.querySelectorAll("[data-key]").forEach(btn => {

        btn.onclick = () => {
            append(btn.dataset.key);
        };

    });

    const dot = document.getElementById("dot");
    if (dot) {
        dot.onclick = () => append(".");
    }

    const clear = document.getElementById("clear");
    if (clear) {
        clear.onclick = clearBuffer;
    }

    const back = document.getElementById("back");
    if (back) {
        back.onclick = backspace;
    }

    const commit = document.getElementById("commit");
    if (commit) {
        commit.onclick = commitValue;
    }
}

async function refreshSelection() {

    await Excel.run(async (context) => {

        const sheet =
            context.workbook.worksheets.getActiveWorksheet();

        const range =
            context.workbook.getSelectedRange();

        sheet.load("name");

        range.load([
            "address",
            "rowIndex",
            "columnIndex",
            "values"
        ]);

        await context.sync();

        const rowNumber =
            range.rowIndex + 1;

        // デバッグ表示
        setStatus(
            `シート:${sheet.name} 行:${rowNumber}`
        );

        target = null;
        mode = null;

        if (sheet.name !== "受注一覧") {

            updateDisplay();

            return;
        }

        /*
         * まずはテスト
         * 行15と20だけ対象
         */

        if (rowNumber === 15) {

            mode = "remain";

        }
        else if (rowNumber === 20) {

            mode = "ton";

        }
        else {

            updateDisplay();

            return;
        }

        target = {
            address: range.address
        };

        const value =
            range.values[0][0];

        if (
            value !== null &&
            value !== undefined &&
            value !== ""
        ) {

            buffer = String(value);

        } else {

            buffer = "";

        }

        updateDisplay();

    });

}

function append(key) {

    if (!mode) {
        return;
    }

    if (
        key === "." &&
        mode !== "ton"
    ) {
        return;
    }

    if (
        key === "." &&
        buffer.includes(".")
    ) {
        return;
    }

    if (
        mode === "ton" &&
        buffer.includes(".")
    ) {

        const decimal =
            buffer.split(".")[1];

        if (
            decimal &&
            decimal.length >= 3
        ) {

            return;
        }
    }

    buffer += key;

    updateDisplay();
}

function clearBuffer() {

    buffer = "";

    updateDisplay();
}

function backspace() {

    buffer = buffer.slice(0, -1);

    updateDisplay();
}

function updateDisplay() {

    const modeElement =
        document.getElementById("mode");

    const valueElement =
        document.getElementById("value");

    if (modeElement) {

        modeElement.textContent =
            mode === "ton"
                ? "トン数"
                : mode === "remain"
                ? "残数"
                : "対象外";
    }

    if (valueElement) {

        valueElement.textContent =
            buffer || "-";
    }

    const dot =
        document.getElementById("dot");

    if (dot) {

        dot.disabled =
            mode !== "ton";
    }

    const commit =
        document.getElementById("commit");

    if (commit) {

        commit.disabled =
            !target;
    }

}

async function commitValue() {

    if (
        !target ||
        buffer === ""
    ) {

        return;
    }

    const value =
        Number(buffer);

    if (!Number.isFinite(value)) {

        setStatus(
            "数値を入力してください",
            true
        );

        return;
    }

    await Excel.run(async (context) => {

        const sheet =
            context.workbook
                .worksheets
                .getItem("受注一覧");

        const address =
            target.address
                .split("!")
                .pop();

        const cell =
            sheet.getRange(address);

        cell.setValue(value);

        await context.sync();

    });

    setStatus("入力完了");

}

function setStatus(
    message,
    isError = false
) {

    const status =
        document.getElementById("status");

    if (!status) {
        return;
    }

    status.textContent =
        message;

    status.className =
        isError
            ? "error"
            : "";
}
