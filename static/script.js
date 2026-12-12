
document.addEventListener("DOMContentLoaded", function () {

    const form = document.getElementById("uploadForm");
    const masterInput = document.getElementById("masterFile");
    const locationInput = document.getElementById("locationFile");
    const compareButton = document.querySelector(".compare-button");

    const status = document.getElementById("status");
    const previewSection = document.getElementById("previewSection");

    const MAX_FILE_SIZE = 20 * 1024 * 1024;

    // Validate uploaded Excel file
    function validateFile(file, label) {

        if (!file) {
            throw new Error("Please select " + label + ".");
        }

        const extension = file.name.split(".").pop().toLowerCase();

        if (!["xlsx", "xls"].includes(extension)) {
            throw new Error(label + " must be an Excel file.");
        }

        if (file.size > MAX_FILE_SIZE) {
            throw new Error(label + " exceeds the 20 MB limit.");
        }

        return true;
    }

    // Escape HTML values
    function escapeHTML(value) {
        return String(value ?? "").replace(/[&<>"']/g, function (char) {
            return {
                "&": "&amp;",
                "<": "&lt;",
                ">": "&gt;",
                '"': "&quot;",
                "'": "&#39;"
            }[char];
        });
    }

    // Read and display Excel workbook
    async function readExcel(file, containerId, title) {

        const container = document.getElementById(containerId);

        const buffer = await file.arrayBuffer();

        const workbook = XLSX.read(buffer, {
            type: "array",
            cellDates: true
        });

        let output = `
            <h3>${escapeHTML(title)}</h3>
            <p>File: ${escapeHTML(file.name)}</p>
            <p>Total Worksheets: ${workbook.SheetNames.length}</p>
        `;

        workbook.SheetNames.forEach(function (sheetName) {

            const worksheet = workbook.Sheets[sheetName];

            const rows = XLSX.utils.sheet_to_json(worksheet, {
                header: 1,
                defval: "",
                raw: false
            });

            const columns = rows.length ? rows[0] : [];
            const previewRows = rows.slice(1, 11);

            output += `
                <div class="sheet-card">

                    <h4>Worksheet: ${escapeHTML(sheetName)}</h4>

                    <p>Total Data Rows: ${Math.max(rows.length - 1, 0)}</p>

                    <h4>Columns</h4>

                    <div class="column-list">
                        ${columns.map(col =>
                            `<span>${escapeHTML(col)}</span>`
                        ).join("")}
                    </div>

                    <h4>Data Preview (First 10 Rows)</h4>

                    <div class="table-wrapper">
                        <table>
                            <thead>
                                <tr>
                                    ${columns.map(col =>
                                        `<th>${escapeHTML(col)}</th>`
                                    ).join("")}
                                </tr>
                            </thead>

                            <tbody>
                                ${previewRows.map(row => `
                                    <tr>
                                        ${columns.map((col, index) =>
                                            `<td>${escapeHTML(row[index])}</td>`
                                        ).join("")}
                                    </tr>
                                `).join("")}
                            </tbody>
                        </table>
                    </div>

                </div>
            `;
        });

        container.innerHTML = output;
    }

    // Display selected filenames
    function showFileName(input) {

        input.addEventListener("change", function () {

            const file = this.files[0];

            let message = this.parentElement.querySelector(
                ".selected-file"
            );

            if (!message) {
                message = document.createElement("div");
                message.className = "selected-file";
                this.insertAdjacentElement("afterend", message);
            }

            message.textContent = file
                ? "Selected: " + file.name
                : "";
        });
    }

    showFileName(masterInput);
    showFileName(locationInput);

    // Process uploaded files
    form.addEventListener("submit", async function (event) {

        event.preventDefault();

        try {

            status.textContent = "";
            status.className = "";

            validateFile(masterInput.files[0], "Master Excel file");
            validateFile(locationInput.files[0], "Location Excel file");

            if (typeof XLSX === "undefined") {
                throw new Error("Excel library could not be loaded. Check your internet connection.");
            }

            compareButton.disabled = true;
            compareButton.textContent = "Reading Excel Files...";

            await readExcel(
                masterInput.files[0],
                "masterPreview",
                "Master Excel Information"
            );

            await readExcel(
                locationInput.files[0],
                "locationPreview",
                "Location Excel Information"
            );

            previewSection.style.display = "block";

            status.textContent =
                "Both Excel files were read successfully!";

            status.className = "alert success";

        } catch (error) {

            status.textContent = error.message;
            status.className = "alert error";

        } finally {

            compareButton.disabled = false;
            compareButton.textContent = "⚖ Compare Stock";

        }

    });

});
