/* =========================================================
   MEDICAL PRICING INTELLIGENCE DASHBOARD
   Corrected frontend aligned with updated index.html
========================================================= */

"use strict";


/* =========================================================
   1. CONFIGURATION
========================================================= */

const API = {
    health: "/health",
    scrape: "/api/scrape",
    dashboard: "/api/dashboard",
    history: "/api/history",
    changes: "/api/price-changes",
    locations: "/api/locations",
    analytics: "/api/analytics",
    quality: "/api/data-quality"
};

const MAX_FILES = 10;
const MAX_WEBSITES = 50;

const $ = id => document.getElementById(id);


/* =========================================================
   2. DOM ELEMENTS
========================================================= */

const websiteUrls = $("websiteUrls");
const urlFile = $("urlFile");
const addFilesBtn = $("addFilesBtn");
const fileInfo = $("fileInfo");
const selectedFilesList = $("selectedFilesList");

const scrapeBtn = $("scrapeBtn");
const downloadBtn = $("downloadBtn");
const messageBox = $("message");

const resultsSection = $("results");
const websiteSummary = $("websiteSummary");
const separateResults = $("separateResults");

const failedWebsitesSection = $("failedWebsitesSection");
const failedResults = $("failedResults");

const noPricingSection = $("noPricingSection");
const noPricingResults = $("noPricingResults");


/* =========================================================
   3. APPLICATION STATE
========================================================= */

let selectedFiles = [];
let latestExcelDownloadUrl = "";

let allWebsiteResults = [];
let allPricingRecords = [];
let currentComparisonRecords = [];

let currentLocations = [];
let currentHistory = [];
let latestPriceChanges = [];


/* =========================================================
   4. GENERAL HELPERS
========================================================= */

function createElement(tag, className = "", text = "") {

    const element = document.createElement(tag);

    if (className) {
        element.className = className;
    }

    if (text !== null && text !== undefined) {
        element.textContent = String(text);
    }

    return element;
}


function setText(id, value) {

    const element = $(id);

    if (!element) return;

    element.textContent =
        value === null || value === undefined
            ? "0"
            : String(value);
}


function safeNumber(value) {

    const number = Number(value);

    return Number.isFinite(number) ? number : 0;
}


function formatMoney(value, currency = "USD") {

    if (value === null || value === undefined || value === "") {
        return "N/A";
    }

    const number = Number(value);

    if (!Number.isFinite(number)) {
        return String(value);
    }

    const validCurrency = /^[A-Z]{3}$/.test(
        String(currency || "").toUpperCase()
    )
        ? String(currency).toUpperCase()
        : "USD";

    try {

        return new Intl.NumberFormat("en-US", {
            style: "currency",
            currency: validCurrency,
            maximumFractionDigits: 2
        }).format(number);

    } catch {

        return `${validCurrency} ${number.toFixed(2)}`;
    }
}


function formatDate(value) {

    if (!value) return "N/A";

    const date = new Date(value);

    if (Number.isNaN(date.getTime())) {
        return String(value);
    }

    return date.toLocaleString();
}


function getTimestamp(value) {

    if (!value) return 0;

    const timestamp = Date.parse(value);

    return Number.isFinite(timestamp) ? timestamp : 0;
}


function showMessage(message, type = "info") {

    if (!messageBox) return;

    messageBox.replaceChildren();

    const element = createElement(
        "div",
        `message ${type}`,
        message
    );

    messageBox.appendChild(element);
}


function clearMessage() {

    if (messageBox) {
        messageBox.replaceChildren();
    }
}


function showEmptyMessage(container, message) {

    if (!container) return;

    container.replaceChildren();

    container.appendChild(
        createElement("p", "empty-state", message)
    );
}


function appendCell(row, value) {

    const cell = createElement(
        "td",
        "",
        value === null || value === undefined || value === ""
            ? "N/A"
            : value
    );

    row.appendChild(cell);

    return cell;
}


function appendLinkCell(row, url) {

    const cell = document.createElement("td");

    if (!url) {
        cell.textContent = "N/A";
        row.appendChild(cell);
        return;
    }

    try {

        const parsed = new URL(url, window.location.origin);

        if (!["http:", "https:"].includes(parsed.protocol)) {
            throw new Error("Invalid URL");
        }

        const link = createElement(
            "a",
            "download-link",
            "Open Source"
        );

        link.href = parsed.href;
        link.target = "_blank";
        link.rel = "noopener noreferrer";

        cell.appendChild(link);

    } catch {

        cell.textContent = "Invalid URL";
    }

    row.appendChild(cell);
}


async function fetchJSON(url, options = {}) {

    const response = await fetch(url, {
        ...options,
        headers: {
            ...(options.headers || {})
        }
    });

    let data;

    try {
        data = await response.json();
    } catch {
        throw new Error("The server returned an invalid response.");
    }

    if (!response.ok || data.success === false) {

        throw new Error(
            data.error || `Request failed: ${response.status}`
        );
    }

    return data;
}


function createTable(headers, rows) {

    const wrapper = createElement("div", "table-wrapper");
    const table = document.createElement("table");

    const thead = document.createElement("thead");
    const headerRow = document.createElement("tr");

    headers.forEach(header => {
        headerRow.appendChild(
            createElement("th", "", header)
        );
    });

    thead.appendChild(headerRow);
    table.appendChild(thead);

    const tbody = document.createElement("tbody");

    if (!rows || rows.length === 0) {

        const row = document.createElement("tr");

        const cell = createElement(
            "td",
            "",
            "No data available yet."
        );

        cell.colSpan = headers.length;
        row.appendChild(cell);
        tbody.appendChild(row);

    } else {

        rows.forEach(values => {

            const row = document.createElement("tr");

            values.forEach(value => {

                if (value && value.__link) {
                    appendLinkCell(row, value.__link);
                } else {
                    appendCell(row, value);
                }

            });

            tbody.appendChild(row);
        });
    }

    table.appendChild(tbody);
    wrapper.appendChild(table);

    return wrapper;
}


/* =========================================================
   5. NAVIGATION
========================================================= */

function initializeNavigation() {

    const navLinks = document.querySelectorAll(".nav-link");

    const sections = document.querySelectorAll(
        ".dashboard-section"
    );

    function activateLink(targetId) {

        navLinks.forEach(link => {

            const active =
                link.getAttribute("href") === `#${targetId}`;

            link.classList.toggle("active", active);
        });
    }

    navLinks.forEach(link => {

        link.addEventListener("click", event => {

            const targetId = link.getAttribute("href");

            if (!targetId || !targetId.startsWith("#")) return;

            const target = $(targetId.slice(1));

            if (!target) return;

            event.preventDefault();

            target.scrollIntoView({
                behavior: "smooth",
                block: "start"
            });

            activateLink(target.id);
            history.replaceState(null, "", targetId);
        });
    });

    if ("IntersectionObserver" in window) {

        const observer = new IntersectionObserver(entries => {

            const visible = entries
                .filter(entry => entry.isIntersecting)
                .sort(
                    (a, b) =>
                        b.intersectionRatio - a.intersectionRatio
                );

            if (visible.length > 0) {
                activateLink(visible[0].target.id);
            }

        }, {
            rootMargin: "-15% 0px -65% 0px",
            threshold: [0, 0.1, 0.3, 0.5]
        });

        sections.forEach(section => observer.observe(section));
    }

    const initialSection = location.hash
        ? $(location.hash.slice(1))
        : $("scraper");

    activateLink(
        initialSection?.id || "scraper"
    );
}


/* =========================================================
   6. SYSTEM HEALTH
========================================================= */

async function checkSystemHealth() {

    const statusBox = $("systemStatus");

    if (!statusBox) return;

    try {

        const data = await fetchJSON(API.health);

        const connected = data.database === "connected";

        statusBox.replaceChildren();

        const dot = createElement(
            "span",
            "status-dot"
        );

        statusBox.appendChild(dot);

        statusBox.appendChild(
            createElement(
                "span",
                "",
                connected ? "System Online" : "Database Unavailable"
            )
        );

        statusBox.classList.toggle(
            "system-error",
            !connected
        );

    } catch (error) {

        statusBox.textContent = "System Offline";
        statusBox.classList.add("system-error");

        console.error("Health check failed:", error);
    }
}


/* =========================================================
   7. FILE UPLOAD MANAGEMENT
========================================================= */

function updateFileInput() {

    if (!urlFile || typeof DataTransfer === "undefined") {
        return;
    }

    const transfer = new DataTransfer();

    selectedFiles.forEach(file => {
        transfer.items.add(file);
    });

    urlFile.files = transfer.files;
}


function renderSelectedFiles() {

    if (!selectedFilesList) return;

    selectedFilesList.replaceChildren();

    if (selectedFiles.length === 0) {

        if (fileInfo) {
            fileInfo.textContent = "No files selected.";
        }

        return;
    }

    if (fileInfo) {
        fileInfo.textContent =
            `${selectedFiles.length} of ${MAX_FILES} files selected.`;
    }

    selectedFiles.forEach((file, index) => {

        const item = createElement(
            "div",
            "selected-file-item"
        );

        const details = createElement(
            "span",
            "",
            `${file.name} (${(file.size / 1024).toFixed(1)} KB)`
        );

        const removeButton = createElement(
            "button",
            "remove-file-btn",
            "Remove"
        );

        removeButton.type = "button";

        removeButton.addEventListener("click", () => {

            selectedFiles.splice(index, 1);

            updateFileInput();
            renderSelectedFiles();
        });

        item.appendChild(details);
        item.appendChild(removeButton);

        selectedFilesList.appendChild(item);
    });
}


if (urlFile) {

    urlFile.addEventListener("change", () => {

        const incomingFiles = Array.from(urlFile.files || []);

        let hasError = false;

        for (const file of incomingFiles) {

            const alreadySelected = selectedFiles.some(
                existing =>
                    existing.name === file.name &&
                    existing.size === file.size &&
                    existing.lastModified === file.lastModified
            );

            if (alreadySelected) continue;

            if (selectedFiles.length >= MAX_FILES) {

                showMessage(
                    `Maximum ${MAX_FILES} files are allowed.`,
                    "error"
                );

                hasError = true;
                break;
            }

            const extension = file.name
                .split(".")
                .pop()
                .toLowerCase();

            if (!["csv", "xlsx", "xlsm"].includes(extension)) {

                showMessage(
                    `Unsupported file: ${file.name}`,
                    "error"
                );

                hasError = true;
                continue;
            }

            selectedFiles.push(file);
        }

        updateFileInput();
        renderSelectedFiles();

        if (!hasError) clearMessage();
    });
}


if (addFilesBtn && urlFile) {

    addFilesBtn.addEventListener("click", () => {

        if (selectedFiles.length >= MAX_FILES) {

            showMessage(
                `You can upload a maximum of ${MAX_FILES} files.`,
                "error"
            );

            return;
        }

        urlFile.click();
    });
}


/* =========================================================
   8. SCRAPING SUMMARY
========================================================= */

function renderScrapeSummary(summary) {

    if (!websiteSummary) return;

    websiteSummary.replaceChildren();

    const cards = [
        ["Total Websites", summary.total_websites],
        ["Successful", summary.successful_websites],
        ["Failed", summary.failed_websites],
        ["No Pricing", summary.no_pricing_websites],
        ["Pricing Records", summary.total_records],
        ["Price Changes", summary.price_changes],
        ["Quality Issues", summary.quality_issues]
    ];

    cards.forEach(([label, value]) => {

        const card = createElement("div", "summary-card");

        card.appendChild(
            createElement("h3", "", label)
        );

        card.appendChild(
            createElement("p", "", safeNumber(value))
        );

        websiteSummary.appendChild(card);
    });
}


/* =========================================================
   9. FAILED AND NO-PRICING WEBSITES
========================================================= */

function renderFailedWebsites(results) {

    if (!failedWebsitesSection || !failedResults) return;

    failedResults.replaceChildren();

    if (!results || results.length === 0) {
        failedWebsitesSection.hidden = true;
        return;
    }

    failedWebsitesSection.hidden = false;

    results.forEach(result => {

        const card = createElement(
            "div",
            "website-card failed-card"
        );

        card.appendChild(
            createElement(
                "h4",
                "",
                result.url || "Unknown Website"
            )
        );

        card.appendChild(
            createElement(
                "p",
                "",
                result.message || "Website could not be processed."
            )
        );

        card.appendChild(
            createElement("span", "status failed", "Failed")
        );

        failedResults.appendChild(card);
    });
}


function renderNoPricingWebsites(results) {

    if (!noPricingSection || !noPricingResults) return;

    noPricingResults.replaceChildren();

    if (!results || results.length === 0) {
        noPricingSection.hidden = true;
        return;
    }

    noPricingSection.hidden = false;

    results.forEach(result => {

        const card = createElement("div", "website-card");

        card.appendChild(
            createElement(
                "h4",
                "",
                result.url || "Unknown Website"
            )
        );

        card.appendChild(
            createElement(
                "p",
                "",
                result.message ||
                "No supported public pricing data was found."
            )
        );

        noPricingResults.appendChild(card);
    });
}


/* =========================================================
   10. WEBSITE-WISE SCRAPING RESULTS
========================================================= */

function renderWebsiteResults(results) {

    if (!separateResults) return;

    separateResults.replaceChildren();

    if (!results || results.length === 0) {

        separateResults.appendChild(
            createElement(
                "div",
                "card",
                "No website results available."
            )
        );

        return;
    }

    results.forEach(result => {

        const card = createElement("div", "website-card");
        const header = createElement("div", "website-card-header");

        header.appendChild(
            createElement(
                "h3",
                "",
                result.url || "Unknown Website"
            )
        );

        const statusLabel =
            result.status === "success"
                ? "Success"
                : result.status === "no_pricing"
                    ? "No Pricing"
                    : "Failed";

        header.appendChild(
            createElement(
                "span",
                `status ${result.status === "failed" ? "failed" : ""}`,
                statusLabel
            )
        );

        card.appendChild(header);

        card.appendChild(
            createElement("p", "", result.message || "")
        );

        card.appendChild(
            createElement(
                "p",
                "",
                `Records: ${safeNumber(result.records_count)} | ` +
                `Pages checked: ${safeNumber(result.pages_checked)} | ` +
                `PDFs checked: ${safeNumber(result.pdfs_checked)}`
            )
        );

        if (result.download_url) {

            const link = createElement(
                "a",
                "download-link",
                "Download CSV"
            );

            link.href = result.download_url;
            link.download = "";

            card.appendChild(link);
        }

        const records = Array.isArray(result.records)
            ? result.records
            : [];

        if (records.length > 0) {

            const table = createTable(
                ["Service", "Price", "Modality", "Contrast", "Source"],
                records.map(record => [
                    record.Service,
                    record.Price,
                    record.Modality,
                    record.Contrast,
                    { __link: record.Source }
                ])
            );

            card.appendChild(table);
        }

        separateResults.appendChild(card);
    });
}


/* =========================================================
   11. START SCRAPING
========================================================= */

async function startScraping() {

    if (!scrapeBtn) return;

    const manualText = websiteUrls
        ? websiteUrls.value.trim()
        : "";

    if (!manualText && selectedFiles.length === 0) {

        showMessage(
            "Please enter website URLs or upload URL files.",
            "error"
        );

        return;
    }

    const manualUrls = manualText
        .split(/[\n,;]+/)
        .map(url => url.trim())
        .filter(Boolean);

    if (manualUrls.length > MAX_WEBSITES) {

        showMessage(
            `Maximum ${MAX_WEBSITES} manual URLs are allowed.`,
            "error"
        );

        return;
    }

    const formData = new FormData();

    formData.append("urls", manualText);

    selectedFiles.forEach(file => {
        formData.append("files", file);
    });

    scrapeBtn.disabled = true;
    scrapeBtn.textContent = "Scraping in Progress...";

    if (downloadBtn) {
        downloadBtn.disabled = true;
    }

    latestExcelDownloadUrl = "";

    showMessage(
        "Scraping started. Please wait while websites are processed.",
        "info"
    );

    try {

        const data = await fetchJSON(API.scrape, {
            method: "POST",
            body: formData
        });

        const summary = data.summary || {};

        allWebsiteResults = data.website_results || [];

        allPricingRecords = allWebsiteResults.flatMap(result =>
            Array.isArray(result.records)
                ? result.records.map(record => ({
                    ...record,
                    Website: result.url
                }))
                : []
        );

        latestPriceChanges = data.price_changes || [];

        renderScrapeSummary(summary);

        renderFailedWebsites(data.failed_results || []);

        renderNoPricingWebsites(data.no_pricing_results || []);

        renderWebsiteResults(allWebsiteResults);

        latestExcelDownloadUrl =
            data.excel_download_url ||
            (
                data.excel_file
                    ? `/download-excel/${encodeURIComponent(data.excel_file)}`
                    : ""
            );

        if (downloadBtn) {
            downloadBtn.disabled = !latestExcelDownloadUrl;
        }

        if (resultsSection) {
            resultsSection.hidden = false;
        }

        showMessage(
            `Scraping completed. ` +
            `${safeNumber(summary.total_records)} pricing records collected. ` +
            `Run ID: ${data.run_id || "N/A"}`,
            "success"
        );

        await refreshAllDashboardSections();

        if (resultsSection) {
            resultsSection.scrollIntoView({
                behavior: "smooth",
                block: "start"
            });
        }

    } catch (error) {

        console.error("Scraping error:", error);

        showMessage(
            error.message || "Scraping failed. Please try again.",
            "error"
        );

    } finally {

        scrapeBtn.disabled = false;
        scrapeBtn.textContent = "Start Scraping";
    }
}


if (scrapeBtn) {
    scrapeBtn.addEventListener("click", startScraping);
}


/* =========================================================
   12. EXCEL DOWNLOAD
========================================================= */

if (downloadBtn) {

    downloadBtn.addEventListener("click", () => {

        if (!latestExcelDownloadUrl) {

            showMessage(
                "No Excel report is available. Run scraping first.",
                "error"
            );

            return;
        }

        window.location.href = latestExcelDownloadUrl;
    });
}


/* =========================================================
   13. OVERVIEW API
========================================================= */

async function loadDashboard() {

    const data = await fetchJSON(API.dashboard);
    const summary = data.summary || {};

    setText("overviewCenters", summary.total_centers);
    setText("overviewRecords", summary.total_records);
    setText("overviewRuns", summary.total_runs);
    setText("overviewChanges", summary.total_price_changes);

    renderRecentActivity(data.recent_runs || []);

    return data;
}


function renderRecentActivity(runs) {

    const tbody = $("recentActivity");

    if (!tbody) return;

    tbody.replaceChildren();

    if (!runs || runs.length === 0) {

        const row = document.createElement("tr");

        const cell = createElement(
            "td",
            "",
            "No scraping activity available yet."
        );

        cell.colSpan = 6;
        row.appendChild(cell);
        tbody.appendChild(row);

        return;
    }

    runs.forEach(run => {

        const row = document.createElement("tr");

        appendCell(row, run.id);
        appendCell(row, formatDate(run.started_at));
        appendCell(row, run.total_websites);
        appendCell(row, run.successful_websites);
        appendCell(row, run.failed_websites);
        appendCell(row, run.total_records);

        tbody.appendChild(row);
    });
}


/* =========================================================
   14. PRICE HISTORY API
========================================================= */

async function loadHistory() {

    const data = await fetchJSON(
        `${API.history}?limit=1000`
    );

    currentHistory = data.records || [];

    return currentHistory;
}


function renderHistory(records) {

    const container = $("historyResults");

    if (!container) return;

    container.replaceChildren();

    if (!records || records.length === 0) {

        showEmptyMessage(
            container,
            "Price history will appear after successful scraping runs."
        );

        return;
    }

    const table = createTable(
        [
            "Imaging Center",
            "Service",
            "Price",
            "Modality",
            "Contrast",
            "Fetched At",
            "Source"
        ],
        records.map(record => [
            record.center_name,
            record.service,
            formatMoney(record.price, record.currency),
            record.modality,
            record.contrast,
            formatDate(record.fetched_at),
            { __link: record.source_url }
        ])
    );

    container.appendChild(table);
}


/* =========================================================
   15. PRICE CHANGE TRACKING
========================================================= */

async function loadPriceChanges() {

    const data = await fetchJSON(
        `${API.changes}?limit=1000`
    );

    latestPriceChanges = data.changes || [];

    renderPriceChanges(latestPriceChanges);

    return latestPriceChanges;
}


function getPriceRange(min, max, currency = "USD") {

    const hasMin = min !== null && min !== undefined && min !== "";
    const hasMax = max !== null && max !== undefined && max !== "";

    if (!hasMin && !hasMax) {
        return "N/A";
    }

    if (!hasMin) {
        return formatMoney(max, currency);
    }

    if (!hasMax) {
        return formatMoney(min, currency);
    }

    if (Number(min) === Number(max)) {
        return formatMoney(min, currency);
    }

    return `${formatMoney(min, currency)} - ${formatMoney(max, currency)}`;
}


function getChangeColor(type) {

    const normalized = String(type || "").trim().toLowerCase().replace(/[_-]+/g, " ");

    if (normalized === "increased") {
        return "#ff6b35";
    }

    if (normalized === "decreased") {
        return "#22c55e";
    }

    if (normalized === "no change") {
        return "#94a3b8";
    }

    if (["needs verification", "legacy unverified", "price not found", "scrape failed"].includes(normalized)) {
        return "#f59e0b";
    }

    return "#60a5fa";
}


function getChangeLabel(change) {

    const type = String(change.change_type || "").trim().toLowerCase().replace(/[_-]+/g, " ");
    const verification = String(change.verification_status || "").trim().toLowerCase().replace(/[_-]+/g, " ");
    const currency = change.currency || "USD";
    const verifiedFlag = String(change.is_verified).trim().toLowerCase();

    // Never show a numeric delta for unverified or ambiguous records.
    if (
        verifiedFlag === "0" ||
        verifiedFlag === "false" ||
        verification === "needs verification" ||
        verification === "legacy unverified" ||
        type === "needs verification" ||
        type === "legacy unverified"
    ) {
        return "Needs Verification — no confirmed price difference";
    }

    if (type === "no change") {
        return "No Change — price is unchanged";
    }

    if (type === "price not found") {
        return "Price Not Found — no comparable price available";
    }

    if (type === "scrape failed") {
        return "Scrape Failed — source could not be checked";
    }

    const differenceValue = Number(change.difference);
    const percentageValue = Number(change.percentage_change);

    if ((type === "increased" || type === "decreased") &&
        Number.isFinite(differenceValue) &&
        Number.isFinite(percentageValue)) {
        const amount = formatMoney(Math.abs(differenceValue), currency);
        const percentage = `${Math.abs(percentageValue).toFixed(2)}%`;

        return type === "increased"
            ? `Price increased by ${amount} (+${percentage})`
            : `Price decreased by ${amount} (-${percentage})`;
    }

    if (type === "range changed") {
        return "Price range changed — Needs Verification";
    }

    return change.change_type || "Status unavailable";
}


function createMonitoringCard(change) {

    const card = createElement(
        "div",
        "price-monitoring-card"
    );

    Object.assign(card.style, {
        background: "#080808",
        color: "#ffffff",
        border: "1px solid #252525",
        borderRadius: "16px",
        padding: "24px",
        marginBottom: "18px",
        width: "100%",
        boxSizing: "border-box",
        overflowWrap: "anywhere"
    });


    // Imaging Center heading
    const heading = createElement(
        "h3",
        "",
        `Imaging Center: ${change.center_name || "Unknown Center"}`
    );

    Object.assign(heading.style, {
        color: "#ffffff",
        fontSize: "21px",
        margin: "0 0 22px 0"
    });

    card.appendChild(heading);


    // Service name
    if (change.service) {

        const service = createElement(
            "p",
            "",
            `Service: ${change.service}`
        );

        Object.assign(service.style, {
            color: "#cccccc",
            fontSize: "16px",
            margin: "0 0 18px 0"
        });

        card.appendChild(service);
    }


    const currency = change.currency || "USD";


    // Previous recorded price
    const previousPrice = createElement(
        "div",
        "",
        `Previous recorded price: ${getPriceRange(
            change.previous_min,
            change.previous_max,
            currency
        )}`
    );

    Object.assign(previousPrice.style, {
        color: "#cccccc",
        fontSize: "17px",
        marginBottom: "20px",
        display: "flex",
        justifyContent: "space-between",
        gap: "15px",
        flexWrap: "wrap"
    });

    card.appendChild(previousPrice);


    // New detected price
    const newPrice = createElement(
        "div",
        "",
        `New detected price: ${getPriceRange(
            change.current_min,
            change.current_max,
            currency
        )}`
    );

    Object.assign(newPrice.style, {
        color: "#cccccc",
        fontSize: "17px",
        marginBottom: "20px",
        display: "flex",
        justifyContent: "space-between",
        gap: "15px",
        flexWrap: "wrap"
    });

    card.appendChild(newPrice);


    // Price difference badge
    const badge = createElement(
        "span",
        "",
        getChangeLabel(change)
    );

    Object.assign(badge.style, {
        display: "inline-block",
        background: "#25150e",
        color: getChangeColor(change.change_type),
        padding: "6px 12px",
        borderRadius: "20px",
        fontSize: "14px",
        fontWeight: "600",
        marginBottom: "28px",
        maxWidth: "100%",
        overflowWrap: "anywhere"
    });

    card.appendChild(badge);


    // Divider
    const divider = document.createElement("hr");

    Object.assign(divider.style, {
        border: "none",
        borderTop: "1px solid #252525",
        margin: "0 0 30px 0"
    });

    card.appendChild(divider);


    // Monitoring details heading
    const monitoringHeading = createElement(
        "h3",
        "",
        "Monitoring details"
    );

    Object.assign(monitoringHeading.style, {
        color: "#ffffff",
        fontSize: "19px",
        margin: "0 0 20px 0"
    });

    card.appendChild(monitoringHeading);


    // Observation timestamps
    const previousObservedAt =
        change.previous_fetched_at ||
        change.previous_date ||
        null;

    const currentObservedAt =
        change.current_fetched_at ||
        change.current_date ||
        null;


    // This field must only come from explicit source-side,
    // price-specific revision evidence.
    const sourcePriceChangedAt =
        change.source_price_changed_at || null;

    const sourcePriceEvidence =
        change.source_price_change_evidence || null;


    // Detection timestamp is when our system noticed
    // the difference, not when the provider changed the price.
    const detectedAt = change.detected_at || null;


    const possibleWindow =
        previousObservedAt && currentObservedAt
            ? `${formatDate(previousObservedAt)} to ${formatDate(currentObservedAt)}`
            : "Cannot be determined from available observations";


    const detailItems = [
        `Previous price observed by scraper: ${formatDate(previousObservedAt)}`,

        `New price observed by scraper: ${formatDate(currentObservedAt)}`,

        `Possible price-change window: ${possibleWindow}`,

        `Change detected at: ${formatDate(detectedAt)}`,

        `Website price update time: ${sourcePriceChangedAt
            ? formatDate(sourcePriceChangedAt)
            : "Not provided / not verified"
        }`,

        `Website price update evidence: ${sourcePriceEvidence || "Not provided / not verified"
        }`,

        `Detection status: ${change.change_type || "Price changed"}`,

        "The exact website price-change time cannot be confirmed unless the source publishes price-specific revision history."
    ];


    const details = document.createElement("ul");

    Object.assign(details.style, {
        color: "#eeeeee",
        fontSize: "16px",
        lineHeight: "1.8",
        paddingLeft: "25px",
        margin: "0"
    });


    detailItems.forEach(item => {

        const li = createElement("li", "", item);

        details.appendChild(li);
    });


    card.appendChild(details);


    // Pricing category helps distinguish self-pay, cash, insurance,
    // and other price contexts when the API provides that information.
    if (change.pricing_type) {
        const pricingType = createElement(
            "p",
            "",
            `Pricing type: ${change.pricing_type}`
        );
        Object.assign(pricingType.style, {
            color: "#aaaaaa",
            fontSize: "14px",
            marginTop: "12px"
        });
        card.appendChild(pricingType);
    }


    // Modality information
    if (change.modality || change.contrast) {

        const metadata = createElement(
            "p",
            "",
            `Modality: ${change.modality || "N/A"} | Contrast: ${change.contrast || "N/A"}`
        );

        Object.assign(metadata.style, {
            color: "#aaaaaa",
            fontSize: "14px",
            marginTop: "18px"
        });

        card.appendChild(metadata);
    }


    // Source link
    const sourceUrl = change.source_url ||
        change.current_source_url || change.previous_source_url || null;

    if (sourceUrl) {

        try {

            const parsed = new URL(
                sourceUrl,
                window.location.origin
            );

            if (["http:", "https:"].includes(parsed.protocol)) {

                const source = createElement(
                    "a",
                    "",
                    "Open Source"
                );

                source.href = parsed.href;
                source.target = "_blank";
                source.rel = "noopener noreferrer";

                Object.assign(source.style, {
                    display: "inline-block",
                    color: "#93c5fd",
                    marginTop: "20px",
                    textDecoration: "underline"
                });

                card.appendChild(source);
            }

        } catch (error) {

            console.warn("Invalid price change source URL:", error);
        }
    }

    return card;
}


function renderPriceChanges(changes) {

    const container = $("historyResults");

    if (!container) return;


    let increases = 0;
    let decreases = 0;
    let changedRanges = 0;
    let noChanges = 0;
    let needsVerification = 0;
    let priceNotFound = 0;
    let scrapeFailed = 0;


    (changes || []).forEach(change => {

        const type = String(
            change.change_type || ""
        ).toLowerCase();

        if (type === "increased") {

            increases++;

        } else if (type === "decreased") {

            decreases++;

        } else if (type === "no change") {

            noChanges++;

        } else if (type === "needs verification" ||
                   type === "legacy unverified" ||
                   String(change.verification_status || "").toLowerCase().replace(/[_-]+/g, " ") === "needs verification" ||
                   String(change.verification_status || "").toLowerCase().replace(/[_-]+/g, " ") === "legacy unverified") {

            needsVerification++;

        } else if (type === "range changed") {

            changedRanges++;

        } else if (type === "price not found") {

            priceNotFound++;

        } else if (type === "scrape failed") {

            scrapeFailed++;
        }
    });


    setText("priceIncreases", increases);
    setText("priceDecreases", decreases);
    setText("changedRanges", changedRanges);

    // Update optional counters only when matching elements exist.
    setText("noChanges", noChanges);
    setText("needsVerification", needsVerification);
    setText("priceNotFound", priceNotFound);
    setText("scrapeFailed", scrapeFailed);


    container.replaceChildren();

    if (!changes || changes.length === 0) {

        showEmptyMessage(
            container,
            "No price changes detected yet. Price changes will appear after successive successful scraping runs."
        );

        return;
    }


    const report = createElement(
        "div",
        "price-change-report"
    );

    Object.assign(report.style, {
        display: "flex",
        flexDirection: "column",
        gap: "18px",
        width: "100%"
    });


    changes.forEach(change => {

        const card = createMonitoringCard(change);

        report.appendChild(card);
    });


    container.appendChild(report);
}


/* =========================================================
   16. PRICE COMPARISON
========================================================= */

function buildLatestComparisonRecords(records) {

    const latest = new Map();

    records.forEach(record => {

        const key = [
            record.center_id,
            record.normalized_service,
            record.modality || "",
            record.contrast || "",
            record.currency || "USD",
            record.pricing_type || ""
        ].join("|");


        const existing = latest.get(key);

        const currentTime = getTimestamp(
            record.fetched_at
        );

        const existingTime = getTimestamp(
            existing?.fetched_at
        );


        // Keep the record with the latest observation timestamp.
        // Do not depend on the order returned by the API.
        if (
            !existing ||
            currentTime > existingTime ||
            (
                currentTime === existingTime &&
                safeNumber(record.id) > safeNumber(existing.id)
            )
        ) {

            latest.set(key, record);
        }
    });

    return Array.from(latest.values());
}


async function loadComparison() {

    const data = await fetchJSON(
        `${API.history}?limit=5000`
    );

    currentComparisonRecords = buildLatestComparisonRecords(
        data.records || []
    );

    populateWebsiteFilter(currentComparisonRecords);

    renderComparisonTable();

    return currentComparisonRecords;
}


function populateWebsiteFilter(records) {

    const select = $("websiteFilter");

    if (!select) return;

    const previousValue = select.value;

    const websites = [
        ...new Set(
            records.map(record => record.center_name).filter(Boolean)
        )
    ].sort();

    select.replaceChildren();

    const defaultOption = createElement(
        "option",
        "",
        "All Centers"
    );

    defaultOption.value = "";

    select.appendChild(defaultOption);

    websites.forEach(name => {

        const option = createElement("option", "", name);

        option.value = name;

        select.appendChild(option);
    });

    if (websites.includes(previousValue)) {
        select.value = previousValue;
    }
}


function renderComparisonTable() {

    const container = $("comparisonResults");

    if (!container) return;

    container.replaceChildren();

    const search = (
        $("dashboardSearch")?.value || ""
    ).trim().toLowerCase();

    const modality = $("modalityFilter")?.value || "";
    const contrast = $("contrastFilter")?.value || "";
    const website = $("websiteFilter")?.value || "";
    const sort = $("priceSort")?.value || "";

    let records = [...currentComparisonRecords];

    records = records.filter(record => {

        const matchesSearch =
            !search ||
            [
                record.service,
                record.center_name,
                record.website_url,
                record.city,
                record.state
            ]
                .join(" ")
                .toLowerCase()
                .includes(search);

        const matchesModality =
            !modality || record.modality === modality;

        const matchesContrast =
            !contrast || record.contrast === contrast;

        const matchesWebsite =
            !website || record.center_name === website;

        return (
            matchesSearch &&
            matchesModality &&
            matchesContrast &&
            matchesWebsite
        );
    });

    if (sort === "low-high") {

        records.sort((a, b) =>
            safeNumber(a.min_price) - safeNumber(b.min_price)
        );

    } else if (sort === "high-low") {

        records.sort((a, b) =>
            safeNumber(b.max_price) - safeNumber(a.max_price)
        );
    }

    const table = createTable(
        [
            "Imaging Center",
            "Service",
            "Modality",
            "Contrast",
            "Minimum Price",
            "Maximum Price",
            "State",
            "Source"
        ],
        records.map(record => [
            record.center_name,
            record.service,
            record.modality,
            record.contrast,
            formatMoney(record.min_price, record.currency),
            formatMoney(record.max_price, record.currency),
            record.state,
            { __link: record.source_url }
        ])
    );

    container.appendChild(table);
}


/* =========================================================
   17. LOCATIONS
========================================================= */

async function loadLocations() {

    const data = await fetchJSON(API.locations);

    currentLocations = data.locations || [];

    renderLocations(currentLocations);

    return currentLocations;
}


function renderLocations(locations) {

    const tbody = $("locationResults");
    const stateDistribution = $("stateDistribution");

    if (!tbody) return;

    tbody.replaceChildren();

    const verified = locations.filter(location =>
        location.location_status &&
        location.location_status.toLowerCase() !== "not found"
    );

    if (locations.length === 0) {

        const row = document.createElement("tr");

        const cell = createElement(
            "td",
            "",
            "No verified locations available yet."
        );

        cell.colSpan = 6;
        row.appendChild(cell);
        tbody.appendChild(row);

    } else {

        locations.forEach(location => {

            const row = document.createElement("tr");

            appendCell(row, location.center_name);
            appendCell(row, location.address);
            appendCell(row, location.city);
            appendCell(row, location.state);
            appendCell(row, location.zip);
            appendCell(row, location.location_status);

            tbody.appendChild(row);
        });
    }

    if (!stateDistribution) return;

    stateDistribution.replaceChildren();

    const stateCounts = {};

    verified.forEach(location => {

        if (!location.state) return;

        stateCounts[location.state] =
            (stateCounts[location.state] || 0) + 1;
    });

    const entries = Object.entries(stateCounts)
        .sort((a, b) => b[1] - a[1]);

    if (entries.length === 0) {

        stateDistribution.textContent =
            "State distribution will appear after location data is collected.";

        return;
    }

    entries.forEach(([state, count]) => {

        stateDistribution.appendChild(
            createElement(
                "div",
                "state-distribution-item",
                `${state}: ${count} centers`
            )
        );
    });
}


/* =========================================================
   18. ANALYTICS
========================================================= */

async function loadAnalytics() {

    const data = await fetchJSON(API.analytics);

    renderAnalytics(data);

    return data;
}


function renderAnalytics(data) {

    const modalityContainer = $("modalityAnalytics");
    const statisticsContainer = $("pricingStatistics");

    if (modalityContainer) {

        modalityContainer.replaceChildren();

        const table = createTable(
            [
                "Modality",
                "Records",
                "Average Price",
                "Lowest Price",
                "Highest Price"
            ],
            (data.by_modality || []).map(item => [
                item.modality || "Not Specified",
                item.record_count,
                formatMoney(item.average_price),
                formatMoney(item.lowest_price),
                formatMoney(item.highest_price)
            ])
        );

        modalityContainer.appendChild(table);
    }

    if (statisticsContainer) {

        statisticsContainer.replaceChildren();

        const stats = data.statistics || {};

        const entries = [
            ["Total Pricing Records", stats.total_records],
            ["Average Price", formatMoney(stats.average_price)],
            ["Lowest Price", formatMoney(stats.lowest_price)],
            ["Highest Price", formatMoney(stats.highest_price)],
            ["Centers Analyzed", stats.total_centers]
        ];

        entries.forEach(([label, value]) => {

            const card = createElement("div", "summary-card");

            card.appendChild(
                createElement("h3", "", label)
            );

            card.appendChild(
                createElement(
                    "p",
                    "",
                    value === null || value === undefined ? "N/A" : value
                )
            );

            statisticsContainer.appendChild(card);
        });

        if (Object.keys(stats).length === 0) {
            statisticsContainer.textContent =
                "No analytics available yet.";
        }
    }
}


/* =========================================================
   19. DATA QUALITY
========================================================= */

async function loadDataQuality() {

    const data = await fetchJSON(API.quality);

    setText("checkedRecords", data.checked_records);
    setText("qualityIssues", data.issue_count);

    renderQualityIssues(data.issues || []);

    return data;
}


function renderQualityIssues(issues) {

    const tbody = $("qualityResults");

    if (!tbody) return;

    tbody.replaceChildren();

    if (!issues || issues.length === 0) {

        const row = document.createElement("tr");

        const cell = createElement(
            "td",
            "",
            "No data quality issues detected."
        );

        cell.colSpan = 3;
        row.appendChild(cell);
        tbody.appendChild(row);

        return;
    }

    issues.forEach(issue => {

        const row = document.createElement("tr");

        appendCell(row, issue.record);
        appendCell(row, issue.issue);
        appendCell(row, issue.severity);

        tbody.appendChild(row);
    });
}


/* =========================================================
   20. REFRESH ALL DATABASE SECTIONS
========================================================= */

async function refreshAllDashboardSections() {

    const tasks = [
        ["Dashboard", loadDashboard],
        ["Comparison", loadComparison],
        ["History", loadHistory],
        ["Price Changes", loadPriceChanges],
        ["Locations", loadLocations],
        ["Analytics", loadAnalytics],
        ["Data Quality", loadDataQuality]
    ];

    const results = await Promise.allSettled(
        tasks.map(([, task]) => task())
    );

    results.forEach((result, index) => {

        if (result.status === "rejected") {

            console.error(
                `${tasks[index][0]} refresh failed:`,
                result.reason
            );

            if (
                tasks[index][0] === "Price Changes" &&
                currentHistory.length > 0
            ) {
                renderHistory(currentHistory);
            }
        }
    });
}


/* =========================================================
   21. FILTER EVENTS
========================================================= */

[
    "dashboardSearch",
    "modalityFilter",
    "contrastFilter",
    "websiteFilter",
    "priceSort"
].forEach(id => {

    const element = $(id);

    if (!element) return;

    element.addEventListener(
        id === "dashboardSearch" ? "input" : "change",
        renderComparisonTable
    );
});


/* =========================================================
   22. INITIAL PAGE LOAD
========================================================= */

async function initializeDashboard() {

    initializeNavigation();

    renderSelectedFiles();

    if (resultsSection) {
        resultsSection.hidden = true;
    }

    await checkSystemHealth();

    await refreshAllDashboardSections();

    console.log(
        "Medical Pricing Intelligence Dashboard initialized."
    );
}


document.addEventListener(
    "DOMContentLoaded",
    initializeDashboard
);