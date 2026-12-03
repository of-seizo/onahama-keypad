let buffer = "";
let target = null;
let mode = null;
let currentSection = "";

Office.onReady(async (info) => {

    if (info.host !== Office.HostType.Excel) {
        return;
    }

    bindButtons();

    await refreshSelection();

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

    document
        .querySelectorAll("[data-key]")
        .forEach(btn => {

            btn.onclick = () => {
                append(btn.dataset.key);
            };

        });

    document
        .getElementById("dot")
        .onclick = () => append(".");

    document
        .getElementById("clear")
        .onclick = clearBuffer;

    document
        .getElementById("back")
        .onclick = backspace;

    document
        .getElementById("commit")
        .onclick = commitValue;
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

        target = null;
        mode = null;

        if (
            sheet.name !== "受注一覧"
        ) {

            setStatus(
                "受注一覧シートで使用してください",
                true
            );

            updateDisplay();

            return;
        }

        const row =
            range.rowIndex;

        const labelCell =
            sheet.getCell(row, 0);

        labelCell.load("text");

        await context.sync();

        const label =
            String(labelCell.text || "");

        /*
         * 現在どこのブロックか判定
         */

        for (let r = row; r >= 0; r--) {

            const check =
                sheet.getCell(r, 0);

            check.load("text");

            await context.sync();

            const text =
                String(check.text || "");

            if (
                text.includes("生産第一")
            ) {

                currentSection =
                    "FIRST";

                break;
            }

            if (
                text.includes("生産第二")
            ) {

                currentSection =
                    "SECOND";

                break;
            }
        }

        /*
         * 生産第一 トン数
         */

        if (
            currentSection === "FIRST" &&
            label.includes("トン数")
        ) {

            setStatus(
                "生産第一のトン数は入力不可",
                true
            );

            updateDisplay();

            return;
        }

        /*
         * 残数
         */

        if (
            label.includes("残数")
        ) {

            mode = "remain";
        }

        /*
         * 生産第二以降のトン数
         */

        else if (
            currentSection !== "FIRST" &&
            label.includes("トン数")
        ) {

            mode = "ton";
        }

        else {

            setStatus(
                `対象外 (${label})`,
                true
            );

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
            value !== ""
        ) {

            buffer =
                String(value);

        } else {

            buffer = "";
        }

        setStatus(

            mode === "ton"
            ? "トン数入力"
            : "残数入力"

        );

        updateDisplay();

    });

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

    updateDisplay();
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
        !target;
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
            "小数3桁まで",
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

        if (
            mode === "ton"
        ) {

            cell.setNumberFormat([
                ["0.000"]
            ]);

        } else {

            cell.setNumberFormat([
                ["0"]
            ]);
        }

        await context.sync();
    });

    setStatus(
        "入力完了"
    );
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
