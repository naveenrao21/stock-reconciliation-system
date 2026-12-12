
document.addEventListener("DOMContentLoaded", function () {

    const form = document.querySelector("form");
    const masterInput = document.querySelector(
        'input[name="master_file"]'
    );
    const locationInput = document.querySelector(
        'input[name="location_file"]'
    );
    const compareButton = document.querySelector(
        ".compare-button"
    );

    // Maximum file size: 20 MB
    const MAX_FILE_SIZE = 20 * 1024 * 1024;

    // Validate Excel files
    function validateFile(file, label) {

        if (!file) {
            alert("Please select " + label + ".");
            return false;
        }

        const extension = file.name.split(".").pop().toLowerCase();

        if (!["xlsx", "xls"].includes(extension)) {
            alert(label + " must be an Excel file (.xlsx or .xls).");
            return false;
        }

        if (file.size > MAX_FILE_SIZE) {
            alert(label + " exceeds the 20 MB file size limit.");
            return false;
        }

        return true;
    }

    // Show selected file names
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

            if (file) {
                message.textContent = "Selected: " + file.name;
            } else {
                message.textContent = "";
            }
        });
    }

    showFileName(masterInput);
    showFileName(locationInput);

    // Handle comparison form submission
    form.addEventListener("submit", function (event) {

        const masterFile = masterInput.files[0];
        const locationFile = locationInput.files[0];

        if (!validateFile(masterFile, "Master Excel file")) {
            event.preventDefault();
            return;
        }

        if (!validateFile(locationFile, "Location Excel file")) {
            event.preventDefault();
            return;
        }

        compareButton.disabled = true;
        compareButton.textContent = "Processing Excel Files...";

    });

});
