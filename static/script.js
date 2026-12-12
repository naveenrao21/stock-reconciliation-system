
document.addEventListener("DOMContentLoaded", function () {

    const form = document.getElementById("uploadForm");
    const masterInput = document.getElementById("masterFile");
    const locationInput = document.getElementById("locationFile");
    const compareButton = document.querySelector(".compare-button");

    const status = document.getElementById("status");
    const previewSection = document.getElementById("previewSection");

    const MAX_FILE_SIZE = 20 * 1024 * 1024;

    let reconciliationData = [];

    function validateFile(file, label) {
        if (!file) throw new Error("Please select " + label + ".");

        const extension = file.name.split(".").pop().toLowerCase();

        if (!["xlsx", "xls"].includes(extension)) {
            throw new Error(label + " must be an Excel file.");
        }

        if (file.size > MAX_FILE_SIZE) {
            throw new Error(label + " exceeds the 20 MB limit.");
        }
    }

    function normalize(value) {
        return String(value ?? "").trim().toUpperCase();
    }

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

    function getColumn(headers, columnName) {
        const index = headers.findIndex(
            h => normalize(h) === normalize(columnName)
        );

        if (index === -1) {
            throw new Error("Required column not found: " + columnName);
        }

        return index;
    }

    async function loadSheet(file, requiredColumns) {

        const buffer = await file.arrayBuffer();

        const workbook = XLSX.read(buffer, {
            type: "array",
            cellDates: true
        });

        const sheetName = workbook.SheetNames[0];

        if (!sheetName) {
            throw new Error("No worksheet found in " + file.name);
        }

        const rows = XLSX.utils.sheet_to_json(
            workbook.Sheets[sheetName],
            {
                header: 1,
                defval: "",
                raw: true
            }
        );

        if (rows.length < 2) {
            throw new Error("No data found in " + file.name);
        }

        const headers = rows[0];

        const indexes = {};

        requiredColumns.forEach(column => {
            indexes[column] = getColumn(headers, column);
        });

        return {
            headers,
            rows: rows.slice(1),
            indexes,
            workbook,
            sheetName
        };
    }

    function aggregateStock(data, locationColumn, itemColumn, qtyColumn) {

        const stockMap = new Map();

        data.rows.forEach(row => {

            const location = normalize(row[data.indexes[locationColumn]]);
            const item = normalize(row[data.indexes[itemColumn]]);

            if (!location || !item) return;

            const quantity = Number(
                String(row[data.indexes[qtyColumn]] ?? 0).replace(/,/g, "")
            );

            if (!Number.isFinite(quantity)) {
                throw new Error(
                    "Invalid quantity for item: " + item
                );
            }

            const key = JSON.stringify([location, item]);

            if (!stockMap.has(key)) {
                stockMap.set(key, {
                    location,
                    item,
                    quantity: 0
                });
            }

            stockMap.get(key).quantity += quantity;

        });

        return stockMap;
    }

    function renderPreview(data, containerId, title) {

        const container = document.getElementById(containerId);

        const previewRows = data.rows.slice(0, 10);

        container.innerHTML = `
            <div class="sheet-card">
                <h3>${escapeHTML(title)}</h3>
                <p>Worksheet: ${escapeHTML(data.sheetName)}</p>
                <p>Total Data Rows: ${data.rows.length}</p>

                <div class="table-wrapper">
                    <table>
                        <thead>
                            <tr>
                                ${data.headers.map(h =>
                                    `<th>${escapeHTML(h)}</th>`
                                ).join("")}
                            </tr>
                        </thead>
                        <tbody>
                            ${previewRows.map(row => `
                                <tr>
                                    ${data.headers.map((h, i) =>
                                        `<td>${escapeHTML(row[i])}</td>`
                                    ).join("")}
                                </tr>
                            `).join("")}
                        </tbody>
                    </table>
                </div>
            </div>
        `;
    }

    function compareStock(masterStock, locationStock) {

        const allKeys = new Set([
            ...masterStock.keys(),
            ...locationStock.keys()
        ]);

        const results = [];

        allKeys.forEach(key => {

            const master = masterStock.get(key);
            const location = locationStock.get(key);

            const masterQty = master ? master.quantity : 0;
            const locationQty = location ? location.quantity : 0;

            results.push({
                location: (location || master).location,
                item: (location || master).item,
                masterQty,
                locationQty,
                difference: locationQty - masterQty,
                status: !master
                    ? "Missing in Master"
                    : !location
                        ? "Missing in Location"
                        : locationQty === masterQty
                            ? "Matched"
                            : "Difference"
            });

        });

        return results.sort((a, b) =>
            a.location.localeCompare(b.location) ||
            a.item.localeCompare(b.item)
        );
    }

    function displayResults(results) {

        const matched = results.filter(r => r.status === "Matched").length;
        const differences = results.filter(r => r.status === "Difference").length;
        const missing = results.filter(r => r.status.includes("Missing")).length;

        let html = `
            <div class="sheet-card">
                <h2>Stock Reconciliation Results</h2>

                <p><strong>Total Items:</strong> ${results.length}</p>
                <p><strong>Matched:</strong> ${matched}</p>
                <p><strong>Differences:</strong> ${differences}</p>
                <p><strong>Missing Records:</strong> ${missing}</p>

                <button type="button" id="downloadReport"
                    class="compare-button">
                    Download Difference Excel
                </button>

                <div class="table-wrapper">
                    <table>
                        <thead>
                            <tr>
                                <th>Location</th>
                                <th>Item</th>
                                <th>Master Qty</th>
                                <th>Location Qty</th>
                                <th>Difference Qty</th>
                                <th>Status</th>
                            </tr>
                        </thead>
                        <tbody>
        `;

        results.forEach(r => {

            html += `
                <tr>
                    <td>${escapeHTML(r.location)}</td>
                    <td>${escapeHTML(r.item)}</td>
                    <td>${r.masterQty}</td>
                    <td>${r.locationQty}</td>
                    <td>${r.difference}</td>
                    <td>${escapeHTML(r.status)}</td>
                </tr>
            `;

        });

        html += `
                        </tbody>
                    </table>
                </div>
            </div>
        `;

        const resultContainer = document.getElementById("resultSection");

        if (!resultContainer) {
            const section = document.createElement("section");
            section.id = "resultSection";
            section.className = "preview-section";
            previewSection.insertAdjacentElement("afterend", section);
        }

        document.getElementById("resultSection").innerHTML = html;

        document.getElementById("downloadReport").addEventListener(
            "click",
            downloadExcel
        );
    }

    function downloadExcel() {

        const worksheet = XLSX.utils.json_to_sheet(
            reconciliationData.map(r => ({
                "Location": r.location,
                "Item Name": r.item,
                "Master Qty": r.masterQty,
                "Location Qty": r.locationQty,
                "Difference Qty": r.difference,
                "Status": r.status
            }))
        );

        const workbook = XLSX.utils.book_new();

        XLSX.utils.book_append_sheet(
            workbook,
            worksheet,
            "Stock Difference"
        );

        XLSX.writeFile(workbook, "Stock_Reconciliation_Report.xlsx");
    }

    function showFileName(input) {

        input.addEventListener("change", function () {

            const file = this.files[0];

            let message = this.parentElement.querySelector(".selected-file");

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

    form.addEventListener("submit", async function (event) {

        event.preventDefault();

        try {

            status.textContent = "";
            status.className = "";

            validateFile(masterInput.files[0], "Master Excel file");
            validateFile(locationInput.files[0], "Location Excel file");

            if (typeof XLSX === "undefined") {
                throw new Error("Excel library could not be loaded.");
            }

            compareButton.disabled = true;
            compareButton.textContent = "Comparing Stock...";

            const masterData = await loadSheet(
                masterInput.files[0],
                ["Location", "Item Name", "Closing Qty"]
            );

            const locationData = await loadSheet(
                locationInput.files[0],
                ["Location Name", "Item Name", "Closing"]
            );

            renderPreview(
                masterData,
                "masterPreview",
                "Master Excel Information"
            );

            renderPreview(
                locationData,
                "locationPreview",
                "Location Excel Information"
            );

            const masterStock = aggregateStock(
                masterData,
                "Location",
                "Item Name",
                "Closing Qty"
            );

            const locationStock = aggregateStock(
                locationData,
                "Location Name",
                "Item Name",
                "Closing"
            );

            reconciliationData = compareStock(
                masterStock,
                locationStock
            );

            previewSection.style.display = "block";

            displayResults(reconciliationData);

            status.textContent =
                "Stock comparison completed successfully!";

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
