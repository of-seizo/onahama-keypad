let buffer = "";
let target = null;
let mode = null;

Office.onReady((info) => {

    const status =
        document.getElementById("status");

    status.textContent =
        "Office起動";

    if (info.host !== Office.HostType.Excel) {

        status.textContent =
            "Excelではありません";

        return;
    }

    status.textContent =
        "Excel接続OK";

    bindButtons();

    setInterval(async () => {

        try {

            await refreshSelection();

        }
        catch (e) {

            console.error(e);

            setStatus(
                "ERROR: " + e.message,
                true
            );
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

        const range =
            context.workbook.getSelectedRange();

        range.load([
            "address",
            "rowIndex",
            "columnIndex"
        ]);

        await context.sync();

        const row =
            range.rowIndex + 1;

        const col =
            range.columnIndex + 1;

        let currentMode = "対象外";

        // 生産第一
        if (
            row >= 6 &&
            row <= 55
        ) {

            // D,F,H...
            if (col % 2 === 0) {

                mode = "remain";
                currentMode = "残数";

            } else {

                mode = null;
                currentMode =
                    "生産第一トン数禁止";
            }
        }

        // 生産第二
        else if (
            row >= 57 &&
            row <= 96
        ) {

            if (col % 2 === 0) {

                mode = "remain";
                currentMode = "残数";

            } else {

                mode = "ton";
                currentMode = "トン数";
            }

        } else {

            mode = null;
        }

        target = {
            address: range.address
        };

        setStatus(
            `セル:${range.address}
             行:${row}
             列:${col}
             判定:${currentMode}`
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

    document.getElementById("mode").textContent =

        mode === "ton"
            ? "トン数"
            : mode === "remain"
            ? "残数"
            : "対象外";

    document.getElementById("value").textContent =
        buffer || "-";

    document.getElementById("dot").disabled =
        mode !== "ton";

    document.getElementById("commit").disabled =
        !target;
}

async function commitValue() {

    try {

        if (
            !target ||
            buffer === ""
        ) {
            return;
        }

        const value =
            Number(buffer);

        if (
            !Number.isFinite(value)
        ) {

            setStatus(
                "数値を入力してください",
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

        /*
         * 残数
         */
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

        /*
         * トン数
         */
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

            const sheet =
                context.workbook.worksheets.getItem(
                    "受注一覧"
                );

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

            /*
             * 次セルへ移動
             */
            const nextCell =
                cell.getOffsetRange(
                    0,
                    1
                );

            nextCell.select();

            await context.sync();

        });

        setStatus(
            "入力完了"
        );

    } catch(e) {

        console.error(e);

        setStatus(
            "ERROR : " + e.message,
            true
        );
    }
}

function setStatus(
    message,
    isError = false
) {

    const status =
        document.getElementById("status");

    if (!status) return;

    status.textContent =
        message;

    status.className =
        isError
            ? "error"
            : "";
}
