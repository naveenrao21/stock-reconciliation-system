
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

    // --------------------------------------------------
    // 1. Validate Excel files
    // --------------------------------------------------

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

    // --------------------------------------------------
    // 2. Normalize Excel headers
    // --------------------------------------------------

    function normalizeHeader(value) {

        return String(value ?? "")
            .normalize("NFKC")
            .replace(/[\u200B-\u200D\uFEFF]/g, "")
            .replace(/\u00A0/g, " ")
            .replace(/\s+/g, " ")
            .trim()
            .toUpperCase();
    }

    // --------------------------------------------------
    // 3. Normalize matching keys
    // --------------------------------------------------

    function normalizeKey(value) {

        return String(value ?? "")
            .normalize("NFKC")
            .replace(/[\u200B-\u200D\uFEFF]/g, "")
            .replace(/\u00A0/g, " ")
            .trim()
            .toUpperCase();
    }

    // IMPORTANT:
    // Do not remove punctuation.
    // Do not collapse internal spaces.
    // Do not remove special characters.
    // Only trim leading/trailing spaces and normalize
    // invisible Excel formatting differences.

    // --------------------------------------------------
    // 4. Escape HTML
    // --------------------------------------------------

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

    // --------------------------------------------------
    // 5. Find Excel column index
    // --------------------------------------------------

    function getColumn(headers, acceptedNames, fileName) {

        const names = Array.isArray(acceptedNames)
            ? acceptedNames
            : [acceptedNames];

        const index = headers.findIndex(header =>
            names.some(name =>
                normalizeHeader(header) === normalizeHeader(name)
            )
        );

        if (index === -1) {

            throw new Error(
                "Required column '" + names[0] +
                "' not found in " + fileName +
                ". Found columns: " +
                headers.map(h => String(h ?? "").trim()).join(" | ")
            );

        }

        return index;
    }

    // --------------------------------------------------
    // 6. Read Excel file
    // --------------------------------------------------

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

        // Search first 20 rows for headers
        let headerRowIndex = -1;
        let indexes = null;

        for (let i = 0; i < Math.min(rows.length, 20); i++) {

            const headers = rows[i];

            try {

                indexes = {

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

                headerRowIndex = i;
                break;

            } catch (error) {
                // Check next row
            }
        }

        if (headerRowIndex === -1) {

            throw new Error(
                "Could not find all required columns in " +
                file.name +
                ". Required: Location Name, Item Name, Closing Qty."
            );

        }

        return {

            headers: rows[headerRowIndex],

            rows: rows.slice(headerRowIndex + 1),

            indexes,

            sheetName

        };
    }

    // --------------------------------------------------
    // 7. Aggregate duplicate records
    // --------------------------------------------------

    function aggregateStock(data) {

        const stockMap = new Map();

        data.rows.forEach((row, rowIndex) => {

            const originalLocation = String(
                row[data.indexes.location] ?? ""
            ).trim();

            const originalItem = String(
                row[data.indexes.item] ?? ""
            ).trim();

            if (!originalLocation || !originalItem) {
                return;
            }

            const locationKey = normalizeKey(originalLocation);
            const itemKey = normalizeKey(originalItem);

            if (!locationKey || !itemKey) {
                return;
            }

            const rawQuantity = row[data.indexes.quantity];

            const quantity = Number(
                String(rawQuantity === "" ? 0 : rawQuantity ?? 0)
                    .replace(/,/g, "")
            );

            if (!Number.isFinite(quantity)) {

                throw new Error(
                    "Invalid quantity in " + data.sheetName +
                    ", data row " + (rowIndex + 1) +
                    ", item: " + originalItem
                );

            }

            // Exact normalized location + item key
            const key = JSON.stringify([
                locationKey,
                itemKey
            ]);

            if (!stockMap.has(key)) {

                stockMap.set(key, {

                    location: originalLocation,

                    item: originalItem,

                    quantity: 0

                });

            }

            // Add duplicate quantities
            stockMap.get(key).quantity += quantity;

        });

        return stockMap;
    }

    // --------------------------------------------------
    // 8. Display Excel preview
    // --------------------------------------------------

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

    // --------------------------------------------------
    // 9. Compare Master and Location stock
    // --------------------------------------------------

    function compareStock(masterStock, locationStock) {

        const allKeys = new Set([
            ...masterStock.keys(),
            ...locationStock.keys()
        ]);

        const results = [];

        allKeys.forEach(key => {

            const masterExists = masterStock.has(key);
            const locationExists = locationStock.has(key);

            const master = masterStock.get(key);
            const location = locationStock.get(key);

            const masterQty = masterExists
                ? master.quantity
                : 0;

            const locationQty = locationExists
                ? location.quantity
                : 0;

            // Location Qty - Master Qty
            const difference = locationQty - masterQty;

            let comparisonStatus;

            // Both quantities are zero
            if (masterQty === 0 && locationQty === 0) {

                comparisonStatus = "Matched";

            } else if (!masterExists) {

                comparisonStatus = "Missing in Master";

            } else if (!locationExists) {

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

    // --------------------------------------------------
    // 10. Display reconciliation results
    // --------------------------------------------------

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

                <p>
                    <strong>Total Items:</strong>
                    ${results.length}
                </p>

                <p>
                    <strong>Matched:</strong>
                    ${matched}
                </p>

                <p>
                    <strong>Differences:</strong>
                    ${differences}
                </p>

                <p>
                    <strong>Missing Records:</strong>
                    ${missing}
                </p>

                <button
                    type="button"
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

    // --------------------------------------------------
    // 11. Download Excel report
    // --------------------------------------------------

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

    // --------------------------------------------------
    // 12. Display selected filename
    // --------------------------------------------------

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

    // --------------------------------------------------
    // 13. Main comparison process
    // --------------------------------------------------

    form.addEventListener("submit", async function (event) {

        event.preventDefault();

        try {

            status.textContent = "";
            status.className = "";

            resultSection.innerHTML = "";
            reconciliationData = [];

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

            // Read Master Excel
            const masterData = await loadSheet(
                masterInput.files[0]
            );

            // Read Location Excel
            const locationData = await loadSheet(
                locationInput.files[0]
            );

            // Display previews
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

            // Aggregate duplicate records
            const masterStock = aggregateStock(masterData);

            const locationStock = aggregateStock(locationData);

            // Compare stock
            reconciliationData = compareStock(
                masterStock,
                locationStock
            );

            // Display results
            previewSection.style.display = "block";

            displayResults(reconciliationData);

            status.textContent =
                "Stock comparison completed successfully!";

            status.className = "alert success";

        } catch (error) {

            status.textContent = error.message;

            status.className = "alert error";

            console.error("Stock reconciliation error:", error);

        } finally {

            compareButton.disabled = false;

            compareButton.textContent = "⚖ Compare Stock";

        }

    });

});
