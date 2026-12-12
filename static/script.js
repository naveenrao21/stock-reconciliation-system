
document.addEventListener("DOMContentLoaded", function () {

    const form = document.getElementById("uploadForm");
    const masterInput = document.getElementById("masterFile");
    const locationInput = document.getElementById("locationFile");
    const compareButton = document.querySelector(".compare-button");

    const status = document.getElementById("status");
    const previewSection = document.getElementById("previewSection");
    const resultSection = document.getElementById("resultSection");

    const MAX_FILE_SIZE = 20 * 1024 * 1024;

    let reconciliationData = [];

    // Validate Excel files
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
    }

    // Normalize text: remove extra spaces, line breaks and BOM
    function normalize(value) {
        return String(value ?? "")
            .replace(/^\uFEFF/, "")
            .replace(/\s+/g, " ")
            .trim()
            .toUpperCase();
    }

    // Escape HTML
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

    // Find Excel column index
    // Supports common column name variations
    function getColumn(headers, acceptedNames, fileName) {

        const names = Array.isArray(acceptedNames)
            ? acceptedNames
            : [acceptedNames];

        const index = headers.findIndex(header =>
            names.some(name => normalize(header) === normalize(name))
        );

        if (index === -1) {
            throw new Error(
                "Required column '" + names[0] + "' not found in '" +
                fileName + "'. Found columns: " +
                headers.map(h => String(h ?? "").trim()).join(" | ") +
                ". Please check that the column headers are in the first row."
            );
        }

        return index;
    }

    // Read Excel file
    async function loadSheet(file) {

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

        const indexes = {
            location: getColumn(
                headers,
                ["Location Name", "Location"],
                file.name
            ),

            item: getColumn(
                headers,
                ["Item Name", "Item"],
                file.name
            ),

            quantity: getColumn(
                headers,
                ["Closing Qty", "Closing Quantity"],
                file.name
            )
        };

        return {
            headers,
            rows: rows.slice(1),
            indexes,
            sheetName
        };
    }

    // Aggregate duplicate items by location and item
    function aggregateStock(data) {

        const stockMap = new Map();

        data.rows.forEach(row => {

            const location = normalize(
                row[data.indexes.location]
            );

            const item = normalize(
                row[data.indexes.item]
            );

            if (!location || !item) return;

            const rawQuantity = row[data.indexes.quantity];

            const quantity = Number(
                String(rawQuantity === "" ? 0 : rawQuantity ?? 0)
                    .replace(/,/g, "")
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

    // Display Excel preview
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

    // Compare Master and Location stock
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

            const difference = locationQty - masterQty;

            let comparisonStatus;

            if (!master) {
                comparisonStatus = "Missing in Master";
            } else if (!location) {
                comparisonStatus = "Missing in Location";
            } else if (difference === 0) {
                comparisonStatus = "Matched";
            } else {
                comparisonStatus = "Difference";
            }

            results.push({

                location: (location || master).location,
                item: (location || master).item,
                masterQty,
                locationQty,
                difference,
                status: comparisonStatus

            });

        });

        return results.sort((a, b) =>
            a.location.localeCompare(b.location) ||
            a.item.localeCompare(b.item)
        );
    }

    // Display reconciliation results
    function displayResults(results) {

        const matched = results.filter(
            r => r.status === "Matched"
        ).length;

        const differences = results.filter(
            r => r.status === "Difference"
        ).length;

        const missing = results.filter(
            r => r.status.includes("Missing")
        ).length;

        let html = `

            <div class="sheet-card">

                <h2>Stock Reconciliation Results</h2>

                <p><strong>Total Items:</strong> ${results.length}</p>

                <p><strong>Matched:</strong> ${matched}</p>

                <p><strong>Differences:</strong> ${differences}</p>

                <p><strong>Missing Records:</strong> ${missing}</p>

                <button type="button"
                        id="downloadReport"
                        class="compare-button">
                    Download Difference Excel
                </button>

                <div class="table-wrapper">

                    <table>

                        <thead>
                            <tr>
                                <th>Location Name</th>
                                <th>Item Name</th>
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

        resultSection.innerHTML = html;

        document.getElementById("downloadReport").addEventListener(
            "click",
            downloadExcel
        );
    }

    // Download Excel report
    function downloadExcel() {

        const report = reconciliationData.map(r => ({

            "Location Name": r.location,
            "Item Name": r.item,
            "Master Qty": r.masterQty,
            "Location Qty": r.locationQty,
            "Difference Qty": r.difference,
            "Status": r.status

        }));

        const worksheet = XLSX.utils.json_to_sheet(report);

        const workbook = XLSX.utils.book_new();

        XLSX.utils.book_append_sheet(
            workbook,
            worksheet,
            "Stock Difference"
        );

        XLSX.writeFile(
            workbook,
            "Stock_Reconciliation_Report.xlsx"
        );
    }

    // Display selected filename
    function showFileName(input) {

        input.addEventListener("change", function () {

            const file = this.files[0];

            let message = this.parentElement.querySelector(
                ".selected-file"
            );

            if (!message) {

                message = document.createElement("div");

                message.className = "selected-file";

                this.insertAdjacentElement(
                    "afterend",
                    message
                );

            }

            message.textContent = file
                ? "Selected: " + file.name
                : "";

        });
    }

    showFileName(masterInput);
    showFileName(locationInput);

    // Main comparison process
    form.addEventListener("submit", async function (event) {

        event.preventDefault();

        try {

            status.textContent = "";
            status.className = "";

            resultSection.innerHTML = "";

            validateFile(
                masterInput.files[0],
                "Master Excel file"
            );

            validateFile(
                locationInput.files[0],
                "Location Excel file"
            );

            if (typeof XLSX === "undefined") {
                throw new Error(
                    "Excel library could not be loaded."
                );
            }

            compareButton.disabled = true;
            compareButton.textContent = "Comparing Stock...";

            const masterData = await loadSheet(
                masterInput.files[0]
            );

            const locationData = await loadSheet(
                locationInput.files[0]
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

            const masterStock = aggregateStock(masterData);

            const locationStock = aggregateStock(locationData);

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
