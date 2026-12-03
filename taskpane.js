let buffer = "";
let target = null;
let mode = null;
let currentAddress = "";

Office.onReady(async (info) => {

    document.getElementById("status").textContent =
        "Office Ready";

    if (info.host !== Office.HostType.Excel) {
        return;
    }

    document.getElementById("status").textContent =
        "Excel Ready";

    bindButtons();

    await refreshSelection();

   Office.context.document.addHandlerAsync(
    Office.EventType.DocumentSelectionChanged,
    async () => {

        try {

            await refreshSelection();

        }
        catch (e) {

            console.error(e);

            setStatus(
                "ERROR : " + e.message,
                true
            );
        }

    }
);

});

function bindButtons() {

    document
        .querySelectorAll("[data-key]")
        .forEach(btn => {

            btn.addEventListener(
                "click",
                () => append(btn.dataset.key)
            );

        });

    document
        .getElementById("dot")
        .addEventListener(
            "click",
            () => append(".")
        );

    document
        .getElementById("clear")
        .addEventListener(
            "click",
            clearBuffer
        );

    document
        .getElementById("back")
        .addEventListener(
            "click",
            backspace
        );

    document
        .getElementById("commit")
        .addEventListener(
            "click",
            commitValue
        );
}

async function refreshSelection() {

    try {


        await Excel.run(async (context) => {

            const sheet =
                context.workbook.worksheets
                    .getActiveWorksheet();

            sheet.load("name");

            await context.sync();

            setStatus(
                "シート:" +
                sheet.name
            );

        });

    }
    catch (e) {

        console.error(e);

        setStatus(
            "ERROR:" + e.message,
            true
        );
    }

}

function append(key) {

    if (!mode) return;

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

    document
        .getElementById("value")
        .textContent =
        buffer;
}

function clearBuffer() {

    buffer = "";

    updateDisplay();
}

function backspace() {

    buffer =
        buffer.slice(0, -1);

    updateDisplay();
}

function updateDisplay() {

    document
        .getElementById("mode")
        .textContent =

        mode === "ton"
            ? "トン数"
            : mode === "remain"
            ? "残数"
            : "対象外";

    document
        .getElementById("value")
        .textContent =
        buffer || "-";

    document
        .getElementById("dot")
        .disabled =
        mode !== "ton";

    document
        .getElementById("commit")
        .disabled =
        !target || !mode;
}

async function commitValue() {

    try {

        if (
            !target ||
            !mode
        ) {
            return;
        }

        if (
            buffer === ""
        ) {

            setStatus(
                "数値を入力してください",
                true
            );

            return;
        }

        const value =
            Number(buffer);

        if (
            !Number.isFinite(value)
        ) {

            setStatus(
                "数値形式エラー",
                true
            );

            return;
        }

        if (
            value < 0
        ) {

            setStatus(
                "0以上を入力してください",
                true
            );

            return;
        }

        if (
            mode === "remain" &&
            !Number.isInteger(value)
        ) {

            setStatus(
                "残数は整数のみ",
                true
            );

            return;
        }

        if (
            mode === "ton" &&
            !/^[0-9]+(\.[0-9]{0,3})?$/
                .test(buffer)
        ) {

            setStatus(
                "トン数は小数3桁まで",
                true
            );

            return;
        }

        await Excel.run(async (context) => {

            const range =
                context.workbook
                    .getSelectedRange();

            range.values =
                [[value]];

            if (
                mode === "ton"
            ) {

                range.numberFormat =
                    [["0.000"]];

            } else {

                range.numberFormat =
                    [["0"]];
            }

            await context.sync();

        });

        setStatus(
            "入力完了"
        );

        currentAddress = "";

    } catch (e) {

        console.error(e);

        setStatus(
            "ERROR : " +
            e.message,
            true
        );
    }
}

function setStatus(
    message,
    isError = false
) {

    const status =
        document.getElementById(
            "status"
       
        );

    status.textContent =
        message;

    status.className =
        isError
            ? "error"
            : "";
}
