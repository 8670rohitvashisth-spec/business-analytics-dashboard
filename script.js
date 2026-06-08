let allData = [];

function displayTable(data) {

    const tableBody = document.getElementById("tableBody");

    if (!tableBody) return;

    tableBody.innerHTML = "";

    data.slice(0, 20).forEach(row => {

        tableBody.innerHTML += `
        <tr>
            <td>${row.Name || ""}</td>
            <td>${row.Rating || ""}</td>
            <td>${row.Phone || ""}</td>
            <td>${row.Website || ""}</td>
            <td>${row.Category || ""}</td>
        </tr>
        `;

    });

}

document.getElementById("excelFile").addEventListener("change", function (e) {

    const file = e.target.files[0];

    if (!file) return;

    const reader = new FileReader();

    reader.onload = function (event) {

        const data = new Uint8Array(event.target.result);

        const workbook = XLSX.read(data, {
            type: "array"
        });

        const sheetName = workbook.SheetNames[0];

        const worksheet =
            workbook.Sheets[sheetName];

        const jsonData =
            XLSX.utils.sheet_to_json(worksheet);

        allData = jsonData;

        // --------------------
        // CATEGORY DROPDOWN
        // --------------------

        const categoryFilter =
            document.getElementById("categoryFilter");

        if (categoryFilter) {

            categoryFilter.innerHTML =
                '<option value="">All Categories</option>';

            const uniqueCategories =
                [...new Set(
                    jsonData
                    .map(row => row.Category)
                    .filter(Boolean)
                )];

            uniqueCategories.forEach(category => {

                categoryFilter.innerHTML += `
                <option value="${category}">
                    ${category}
                </option>
                `;

            });

            document.getElementById("totalCategories").innerText =
                uniqueCategories.length;
        }

        // --------------------
        // KPI CARDS
        // --------------------

        document.getElementById("totalRecords").innerText =
            jsonData.length;

        const ratings =
            jsonData
            .map(row => parseFloat(row.Rating))
            .filter(r => !isNaN(r));

        const avgRating =
            ratings.length
            ? ratings.reduce((a, b) => a + b, 0) / ratings.length
            : 0;

        document.getElementById("averageRating").innerText =
            avgRating.toFixed(2);

        const missingPhone =
            jsonData.filter(row => {

                const phone =
                    String(row.Phone || "")
                    .trim()
                    .toLowerCase();

                return (
                    phone === "" ||
                    phone === "na" ||
                    phone === "n/a" ||
                    phone === "-"
                );

            }).length;

        document.getElementById("missingPhone").innerText =
            missingPhone;

        const missingWebsite =
            jsonData.filter(row => {

                const website =
                    String(row.Website || "")
                    .trim()
                    .toLowerCase();

                return (
                    website === "" ||
                    website === "na" ||
                    website === "n/a" ||
                    website === "-"
                );

            }).length;

        document.getElementById("missingWebsite").innerText =
            missingWebsite;

        const missingBoth =
            jsonData.filter(row => {

                const phone =
                    String(row.Phone || "")
                    .trim()
                    .toLowerCase();

                const website =
                    String(row.Website || "")
                    .trim()
                    .toLowerCase();

                const phoneMissing =
                    phone === "" ||
                    phone === "na" ||
                    phone === "n/a" ||
                    phone === "-";

                const websiteMissing =
                    website === "" ||
                    website === "na" ||
                    website === "n/a" ||
                    website === "-";

                return phoneMissing && websiteMissing;

            }).length;

        document.getElementById("missingBoth").innerText =
            missingBoth;

        // --------------------
        // TABLE
        // --------------------

        displayTable(jsonData);

        // --------------------
        // CATEGORY CHART
        // --------------------

        const categoryCounts = {};

        jsonData.forEach(row => {

            const category =
                row.Category || "Unknown";

            categoryCounts[category] =
                (categoryCounts[category] || 0) + 1;

        });

        const categoryCanvas =
            document.getElementById("categoryChart");

        if (categoryCanvas) {

            new Chart(categoryCanvas, {
                type: "bar",
                data: {
                    labels: Object.keys(categoryCounts),
                    datasets: [{
                        label: "Businesses",
                        data: Object.values(categoryCounts)
                    }]
                }
            });

        }

        // --------------------
        // RATING CHART
        // --------------------

        const ratingBuckets = {
            "0-3": 0,
            "3-4": 0,
            "4-4.5": 0,
            "4.5-5": 0
        };

        ratings.forEach(r => {

            if (r < 3)
                ratingBuckets["0-3"]++;

            else if (r < 4)
                ratingBuckets["3-4"]++;

            else if (r < 4.5)
                ratingBuckets["4-4.5"]++;

            else
                ratingBuckets["4.5-5"]++;

        });

        const ratingCanvas =
            document.getElementById("ratingChart");

        if (ratingCanvas) {

            new Chart(ratingCanvas, {
                type: "pie",
                data: {
                    labels: Object.keys(ratingBuckets),
                    datasets: [{
                        data: Object.values(ratingBuckets)
                    }]
                }
            });

        }

        // --------------------
        // CITY CHART
        // --------------------

        const cityCounts = {};

        jsonData.forEach(row => {

            const address =
                row.Address || "";

            const parts =
                address.split(",");

            if (parts.length > 1) {

                const city =
                    parts[1].trim();

                cityCounts[city] =
                    (cityCounts[city] || 0) + 1;

            }

        });

        const cityCanvas =
            document.getElementById("cityChart");

        if (cityCanvas) {

            new Chart(cityCanvas, {
                type: "bar",
                data: {
                    labels: Object.keys(cityCounts).slice(0, 10),
                    datasets: [{
                        label: "Businesses",
                        data: Object.values(cityCounts).slice(0, 10)
                    }]
                }
            });

        }

        alert("Excel Loaded Successfully!");

    };

    reader.readAsArrayBuffer(file);

});

// --------------------
// SEARCH
// --------------------

document.getElementById("searchBox")
.addEventListener("keyup", function () {

    const searchText =
        this.value.toLowerCase();

    const filteredData =
        allData.filter(row =>
            row.Name &&
            row.Name.toLowerCase()
            .includes(searchText)
        );

    displayTable(filteredData);

});

// --------------------
// CATEGORY FILTER
// --------------------

document.getElementById("categoryFilter")
.addEventListener("change", function () {

    const selectedCategory =
        this.value;

    const filteredData =
        selectedCategory === ""
        ? allData
        : allData.filter(row =>
            row.Category === selectedCategory
        );

    displayTable(filteredData);

});

