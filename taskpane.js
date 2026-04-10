// Initialize the Office Add-in
Office.onReady((info) => {
    if (info.host === Office.HostType.Excel) {
        // Assign the button click event once Office is ready
        document.getElementById("convertBtn").onclick = convertToStationing;
    }
});

async function convertToStationing() {
    try {
        await Excel.run(async (context) => {
            // 1. Get the currently selected cell
            const range = context.workbook.getActiveCell();
            range.load("values");
            await context.sync();

            // 2. Extract the value
            const val = range.values[0][0];
            
            // 3. Check if it's a valid number
            if (typeof val === 'number') {
                // Clear any previous error messages
                document.getElementById("message").innerText = "";

                // 4. Math logic for stationing (e.g., 1250 -> 1+250.00)
                const km = Math.trunc(val / 1000);
                const m = Math.abs(val % 1000).toFixed(2);
                
                // Pad meters with leading zeros if necessary (e.g., 50 -> 050.00)
                const mFormatted = m.padStart(6, '0'); 
                const stationing = `${km}+${mFormatted}`;

                // 5. Write to the cell immediately to the right (offset: 0 rows, 1 column)
                const targetRange = range.getOffsetRange(0, 1);
                targetRange.values = [[stationing]];
                
                // Optional: Auto-fit the column so the text isn't cut off
                targetRange.format.autofitColumns();
            } else {
                // Show error in the taskpane
                document.getElementById("message").innerText = "Please select a cell with a valid number.";
            }

            await context.sync();
        });
    } catch (error) {
        console.error(error);
        document.getElementById("message").innerText = "Error: " + error.message;
    }
}
