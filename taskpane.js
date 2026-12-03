let buffer = "";
let target = null;
let mode = null;

Office.onReady(async (info) => {

    if (info.host !== Office.HostType.Excel) return;

    bindButtons();

    await refreshSelection();

    Office.context.document.addHandlerAsync(
        Office.EventType.DocumentSelectionChanged,
        refreshSelection
    );
});

function bindButtons() {

    document.querySelectorAll("[data-key]").forEach(btn => {

        btn.onclick = () => {
            append(btn.dataset.key);
        };
    });

    document.getElementById("dot").onclick = () => append(".");
    document.getElementById("clear").onclick = clearBuffer;
    document.getElementById("back").onclick = backspace;
    document.getElementById("commit").onclick = commitValue;
}

async function refreshSelection() {

    console.log("row:", rowNumber);
console.log("label:", rowLabel);
console.log("address:", range.address);
    await Excel.run(async (context) => {

        const sheet = context.workbook.worksheets.getActiveWorksheet();
        const range = context.workbook.getSelectedRange();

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
        buffer = "";

        if (sheet.name !== "受注一覧") {

            setStatus("受注一覧シートで使用してください", true);
            updateDisplay();
            return;
        }

        const rowNumber = range.rowIndex + 1;

        const labelRange =
            sheet.getRangeByIndexes(
                range.rowIndex,
                0,
                1,
                2
            );

        labelRange.load("texts");

        await context.sync();

        const rowLabel =
            labelRange.texts.flat().join(" ");

        /*
         * 生産第一トン数
         * 行9は編集禁止
         */
        if (
            rowLabel.includes("トン数") &&
            rowNumber === 9
        ) {

            setStatus(
                "生産第一のトン数は入力できません",
                `ROW:${rowNumber} LABEL:${rowLabel}`
                true
            );

            updateDisplay();
            return;
        }

        /*
         * トン数
         */
        if (rowLabel.includes("トン数")) {

            mode = "ton";
        }

        /*
         * 残数
         */
        else if (rowLabel.includes("残数")) {

            mode = "remain";
        }

        else {

            setStatus(
                "トン数または残数セルを選択してください",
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
            typeof value === "number" ||
            !isNaN(Number(value))
        ) {

            buffer = String(value);
        }

        setStatus(
            mode === "ton"
                ? "トン数入力（小数3桁）"
                : "残数入力（整数のみ）"
        );

        updateDisplay();
    });
}

function append(key) {

    if (!mode) return;

    if (key === ".") {

        if (mode !== "ton") return;

        if (buffer.includes(".")) return;
    }

    if (
        mode === "ton" &&
        buffer.includes(".")
    ) {

        const decimal =
            buffer.split(".")[1];

        if (decimal.length >= 3) {

            return;
        }
    }

    if (buffer === "0" && key !== ".") {

        buffer = "";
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

    if (!target || buffer === "") {

        return;
    }

    const value = Number(buffer);

    if (value < 0) {

        setStatus(
            "0以上の値を入力してください",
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
            "残数は整数のみです",
            true
        );

        return;
    }

    /*
     * トン数
     */
    if (
        mode === "ton" &&
        !/^[0-9]+(\.[0-9]{0,3})?$/.test(buffer)
    ) {

        setStatus(
            "トン数は小数3桁までです",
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
            target.address.split("!").pop();

        const cell =
            sheet.getRange(address);

        cell.setValue(value);

        if (mode === "ton") {

            cell.setNumberFormat([
                ["0.000"]
            ]);
        }
        else {

            cell.setNumberFormat([
                ["0"]
            ]);
        }

        /*
         * 次セルへ自動移動
         */
        const nextCell =
            cell.getOffsetRange(0, 1);

        nextCell.select();

        await context.sync();
    });

    setStatus("入力完了");
}

function setStatus(message, isError = false) {

    const status =
        document.getElementById("status");

    status.textContent = message;

    status.className =
        isError
            ? "error"
            : "";
}
