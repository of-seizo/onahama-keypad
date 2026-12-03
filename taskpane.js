let buffer = "";
let target = null;
let mode = null;
let currentAddress = "";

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

        if (sheet.name !== "受注一覧") {

            mode = null;

            setStatus(
                "受注一覧シートで使用してください",
                true
            );

            updateDisplay();

            return;
        }

        const row =
            range.rowIndex + 1;

        const col =
            range.columnIndex + 1;

        const address =
            range.address;

        /*
         * 同じセルなら再判定しない
         */
        if (
            currentAddress === address &&
            target !== null
        ) {

            return;
        }

        currentAddress =
            address;

        target = {
            address: address
        };

        /*
         * セルが変わった時だけ
         * 値を読み込む
         */
        const value =
            range.values[0][0];

        if (
            value !== null &&
            value !== undefined &&
            value !== ""
        ) {

            buffer =
                String(value);

        } else {

            buffer = "";
        }

        /*
         * C列以降
         */
        if (col < 3) {

            mode = null;

            setStatus(
                "入力対象外列",
                true
            );

            updateDisplay();

            return;
        }

        const isTonColumn =
            col % 2 === 1;

        const isRemainColumn =
            col % 2 === 0;

        /*
         * 生産第一
         */
        if (
            row >= 6 &&
            row <= 55
        ) {

            if (isRemainColumn) {

                mode = "remain";

            } else {

                mode = null;

                setStatus(
                    "生産第一は残数のみ入力可能",
                    true
                );

                updateDisplay();

                return;
            }
        }

        /*
         * 生産第二
         */
        else if (
            row >= 57 &&
            row <= 96
        ) {

            if (isTonColumn) {

                mode = "ton";

            } else {

                mode = "remain";
            }
        }

        else {

            mode = null;

            setStatus(
                "対象外行",
                true
            );

            updateDisplay();

            return;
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

    document.getElementById(
    "value"
    ).textContent = buffer;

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

        currentAddress = "";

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
