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

        if (sheet.name !== "受注一覧") {

            setStatus(
                "受注一覧シートで使用してください",
                true
            );

            updateDisplay();

            return;
        }

        const row =
            range.rowIndex;

        let label = "";

        // 現在の項目判定
        for (
            let r = row;
            r >= Math.max(0, row - 6);
            r--
        ) {

            const cell =
                sheet.getCell(r, 0);

            cell.load("text");

            await context.sync();

            const text =
                String(cell.text || "")
                    .replace(/\s/g, "")
                    .trim();

            if (
                text === "数量" ||
                text === "トン数" ||
                text === "残数"
            ) {

                label = text;
                break;
            }
        }

        // 生産第一・生産第二判定
        currentSection = "";

        for (
            let r = row;
            r >= 0;
            r--
        ) {

            const cell =
                sheet.getCell(r, 0);

            cell.load("text");

            await context.sync();

            const text =
                String(cell.text || "")
                    .replace(/\s/g, "")
                    .trim();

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

        // 生産第一のトン数は禁止
        if (
            currentSection === "FIRST" &&
            label === "トン数"
        ) {

            setStatus(
                "生産第一のトン数は入力不可",
                true
            );

            updateDisplay();

            return;
        }

        // 残数
        if (
            label === "残数"
        ) {

            mode = "remain";
        }

        // 生産第二以降のトン数
        else if (
            label === "トン数"
        ) {

            mode = "ton";
        }

        else {

            setStatus(
                `対象外 (${label || "未判定"})`,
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
            value !== undefined &&
            value !== ""
        ) {

            buffer =
           
