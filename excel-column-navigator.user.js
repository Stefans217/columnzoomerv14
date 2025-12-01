// ==UserScript==
// @name         Excel Column Navigator
// @namespace    http://tampermonkey.net/
// @version      1.0
// @description  Navigate through pasted Excel column values with Ctrl+Arrow keys
// @author       You
// @match        *://*/*
// @grant        none
// @run-at       document-end
// ==/UserScript==

(function () {
    "use strict";

    // State management
    let values = [];
    let currentIndex = -1;
    let currentSubIndex = 0; // Track which instance of duplicate value we're on
    let highlights = [];

    // Create control panel
    const panel = document.createElement("div");
    panel.id = "excel-nav-panel";
    panel.innerHTML = `
        <div id="excel-nav-header">
            <span>📊 Excel Navigator</span>
            <button id="excel-nav-toggle" title="Minimize/Maximize">−</button>
            <button id="excel-nav-close" title="Close">×</button>
        </div>
        <div id="excel-nav-content">
            <div class="excel-nav-section">
                <label for="excel-nav-input">Paste Excel Column:</label>
                <textarea id="excel-nav-input" placeholder="Paste your Excel column here...&#10;Each row will be a search value"></textarea>
            </div>
            <div class="excel-nav-section">
                <button id="excel-nav-load" class="excel-nav-btn primary">Load Values</button>
                <button id="excel-nav-clear" class="excel-nav-btn">Clear</button>
            </div>
            <div class="excel-nav-section" id="excel-nav-status-section" style="display: none;">
                <div class="excel-nav-status">
                    <strong>Status:</strong>
                    <div id="excel-nav-status">No values loaded</div>
                </div>
                <div class="excel-nav-controls">
                    <button id="excel-nav-prev" class="excel-nav-btn" title="Ctrl + ↑">↑ Previous</button>
                    <button id="excel-nav-next" class="excel-nav-btn" title="Ctrl + ↓">↓ Next</button>
                </div>
                <div class="excel-nav-info">
                    <div id="excel-nav-current">Current: <span class="value-display">-</span></div>
                    <div id="excel-nav-position">Position: <span class="value-display">0 / 0</span></div>
                    <div id="excel-nav-instance">Instance: <span class="value-display">0 / 0</span></div>
                    <div id="excel-nav-matches">Matches found: <span class="value-display">0</span></div>
                </div>
            </div>
            <div class="excel-nav-section">
                <div class="excel-nav-help">
                    <strong>Keyboard Shortcuts:</strong>
                    <div>• <kbd>Ctrl</kbd> + <kbd>↓</kbd> - Next value/instance</div>
                    <div>• <kbd>Ctrl</kbd> + <kbd>↑</kbd> - Previous value/instance</div>
                    <div style="margin-top: 4px; font-style: italic;">Cycles through all instances of duplicate values</div>
                </div>
            </div>
        </div>
    `;

    // Add styles
    const style = document.createElement("style");
    style.textContent = `
        #excel-nav-panel {
            position: fixed;
            top: 20px;
            right: 20px;
            width: 280px;
            background: #fff;
            border: 1px solid #ddd;
            border-radius: 4px;
            box-shadow: 0 2px 8px rgba(0, 0, 0, 0.15);
            z-index: 999999;
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
            font-size: 13px;
        }

        #excel-nav-panel.minimized #excel-nav-content {
            display: none;
        }

        #excel-nav-header {
            padding: 8px 10px;
            background: #f5f5f5;
            border-bottom: 1px solid #ddd;
            border-radius: 4px 4px 0 0;
            display: flex;
            justify-content: space-between;
            align-items: center;
            cursor: move;
            user-select: none;
        }

        #excel-nav-header span {
            font-weight: 500;
            font-size: 13px;
            color: #333;
        }

        #excel-nav-header button {
            background: transparent;
            border: none;
            color: #666;
            width: 20px;
            height: 20px;
            cursor: pointer;
            font-size: 16px;
            line-height: 1;
            margin-left: 4px;
        }

        #excel-nav-header button:hover {
            color: #000;
        }

        #excel-nav-content {
            padding: 10px;
        }

        .excel-nav-section {
            margin-bottom: 10px;
        }

        .excel-nav-section:last-child {
            margin-bottom: 0;
        }

        .excel-nav-section label {
            display: block;
            font-size: 12px;
            margin-bottom: 4px;
            color: #333;
        }

        #excel-nav-input {
            width: 100%;
            height: 60px;
            padding: 6px;
            border: 1px solid #ddd;
            border-radius: 3px;
            font-size: 12px;
            font-family: monospace;
            resize: vertical;
            box-sizing: border-box;
        }

        #excel-nav-input:focus {
            outline: none;
            border-color: #4CAF50;
        }

        .excel-nav-btn {
            padding: 6px 12px;
            border: 1px solid #ddd;
            border-radius: 3px;
            background: #fff;
            color: #333;
            cursor: pointer;
            font-size: 12px;
            margin-right: 6px;
        }

        .excel-nav-btn:hover {
            background: #f5f5f5;
        }

        .excel-nav-btn.primary {
            background: #4CAF50;
            color: #fff;
            border-color: #4CAF50;
        }

        .excel-nav-btn.primary:hover {
            background: #45a049;
        }

        .excel-nav-btn:last-child {
            margin-right: 0;
        }

        .excel-nav-status {
            padding: 8px;
            border: 1px solid #e0e0e0;
            border-radius: 3px;
            font-size: 12px;
            margin-bottom: 8px;
            color: #666;
        }

        #excel-nav-status {
            margin-top: 4px;
            font-size: 11px;
        }

        .excel-nav-controls {
            display: flex;
            gap: 6px;
            margin-bottom: 8px;
        }

        .excel-nav-controls button {
            flex: 1;
            margin: 0;
        }

        .excel-nav-info {
            padding: 8px;
            border: 1px solid #e0e0e0;
            border-radius: 3px;
            font-size: 11px;
            color: #666;
        }

        .excel-nav-info > div {
            margin-bottom: 3px;
        }

        .excel-nav-info > div:last-child {
            margin-bottom: 0;
        }

        .value-display {
            font-weight: 500;
            color: #333;
        }

        .excel-nav-help {
            padding: 8px;
            background: #f9f9f9;
            border-radius: 3px;
            font-size: 11px;
            color: #666;
        }

        .excel-nav-help strong {
            display: block;
            margin-bottom: 4px;
            color: #333;
        }

        .excel-nav-help > div {
            margin-bottom: 2px;
        }

        kbd {
            background: #fff;
            padding: 1px 4px;
            border: 1px solid #ccc;
            border-radius: 2px;
            font-size: 10px;
            font-family: monospace;
        }

        .excel-nav-highlight {
            background-color: #FFD700 !important;
            color: #333 !important;
            padding: 2px 4px;
            border-radius: 2px;
            opacity: 0.6;
        }

        .excel-nav-highlight-current {
            background-color: #4CAF50 !important;
            color: #fff !important;
            padding: 2px 4px;
            border-radius: 2px;
            opacity: 1;
            box-shadow: 0 0 0 2px #2E7D32;
        }
    `;

    // Add panel and styles to page
    document.head.appendChild(style);
    document.body.appendChild(panel);

    // Make panel draggable
    let isDragging = false;
    let dragOffset = { x: 0, y: 0 };

    const header = document.getElementById("excel-nav-header");
    header.addEventListener("mousedown", (e) => {
        if (e.target.tagName === "BUTTON") return;
        isDragging = true;
        dragOffset.x = e.clientX - panel.offsetLeft;
        dragOffset.y = e.clientY - panel.offsetTop;
        panel.style.transition = "none";
    });

    document.addEventListener("mousemove", (e) => {
        if (isDragging) {
            panel.style.left = e.clientX - dragOffset.x + "px";
            panel.style.top = e.clientY - dragOffset.y + "px";
            panel.style.right = "auto";
        }
    });

    document.addEventListener("mouseup", () => {
        if (isDragging) {
            isDragging = false;
            panel.style.transition = "all 0.3s ease";
        }
    });

    // Panel controls
    document.getElementById("excel-nav-toggle").addEventListener("click", () => {
        panel.classList.toggle("minimized");
        const btn = document.getElementById("excel-nav-toggle");
        btn.textContent = panel.classList.contains("minimized") ? "+" : "−";
    });

    document.getElementById("excel-nav-close").addEventListener("click", () => {
        panel.style.display = "none";
    });

    // Load values
    document.getElementById("excel-nav-load").addEventListener("click", loadValues);
    document.getElementById("excel-nav-clear").addEventListener("click", clearAll);

    // Navigation buttons
    document.getElementById("excel-nav-prev").addEventListener("click", navigatePrevious);
    document.getElementById("excel-nav-next").addEventListener("click", navigateNext);

    // Keyboard shortcuts
    document.addEventListener("keydown", (e) => {
        if (e.ctrlKey && e.key === "ArrowDown") {
            e.preventDefault();
            navigateNext();
        } else if (e.ctrlKey && e.key === "ArrowUp") {
            e.preventDefault();
            navigatePrevious();
        }
    });

    // Functions
    function loadValues() {
        const input = document.getElementById("excel-nav-input").value.trim();
        if (!input) {
            alert("Please paste some values first!");
            return;
        }

        // Clear previous highlights
        clearHighlights();

        // Parse values (split by newlines and filter empty)
        values = input
            .split("\n")
            .map((v) => v.trim())
            .filter((v) => v.length > 0);

        if (values.length === 0) {
            alert("No valid values found!");
            return;
        }

        // Search and highlight all values
        searchAllValues();

        // Update UI
        document.getElementById("excel-nav-status-section").style.display = "block";
        updateStatus();

        // Start at first value
        currentIndex = -1;
        currentSubIndex = 0;
        navigateNext();
    }

    function searchAllValues() {
        highlights = [];
        let totalMatches = 0;

        values.forEach((value, idx) => {
            const matches = findExactMatches(value);
            if (matches.length > 0) {
                highlights.push({
                    value: value,
                    elements: matches,
                });
                totalMatches += matches.length;
            }
        });

        document.querySelector("#excel-nav-matches .value-display").textContent = totalMatches;
    }

    function findExactMatches(searchValue) {
        const matches = [];
        const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_TEXT, {
            acceptNode: function (node) {
                // Skip script, style, and our panel
                if (node.parentElement.closest("#excel-nav-panel, script, style, noscript")) {
                    return NodeFilter.FILTER_REJECT;
                }
                return NodeFilter.FILTER_ACCEPT;
            },
        });

        let node;
        while ((node = walker.nextNode())) {
            const text = node.nodeValue;
            if (!text) continue;

            // Use word boundary regex for exact matching
            const regex = new RegExp(`\\b${escapeRegex(searchValue)}\\b`, "gi");
            let match;

            while ((match = regex.exec(text)) !== null) {
                matches.push({
                    node: node,
                    startOffset: match.index,
                    endOffset: match.index + match[0].length,
                    value: match[0],
                });
            }
        }

        return matches;
    }

    function escapeRegex(str) {
        return str.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    }

    function navigateNext() {
        if (values.length === 0) return;

        // First time navigation
        if (currentIndex === -1) {
            currentIndex = 0;
            currentSubIndex = 0;
            navigateToValue();
            return;
        }

        // Get current match count
        const currentValue = values[currentIndex];
        const currentMatches = findExactMatches(currentValue);
        const matchCount = currentMatches.length;

        // If we have multiple instances of the current value, cycle through them first
        if (matchCount > 1 && currentSubIndex < matchCount - 1) {
            currentSubIndex++;
        } else {
            // Move to next value and reset sub-index
            currentIndex = (currentIndex + 1) % values.length;
            currentSubIndex = 0;
        }

        navigateToValue();
    }

    function navigatePrevious() {
        if (values.length === 0) return;

        // First time navigation
        if (currentIndex === -1) {
            currentIndex = values.length - 1;
            const lastValue = values[currentIndex];
            const lastMatches = findExactMatches(lastValue);
            currentSubIndex = Math.max(0, lastMatches.length - 1);
            navigateToValue();
            return;
        }

        // Get current match count
        const currentValue = values[currentIndex];
        const currentMatches = findExactMatches(currentValue);
        const matchCount = currentMatches.length;

        // If we have multiple instances of the current value and we're not at the first, go back
        if (matchCount > 1 && currentSubIndex > 0) {
            currentSubIndex--;
        } else {
            // Move to previous value and set sub-index to last instance
            currentIndex = currentIndex <= 0 ? values.length - 1 : currentIndex - 1;

            // Set sub-index to the last instance of the new value
            const newValue = values[currentIndex];
            const newMatches = findExactMatches(newValue);
            currentSubIndex = Math.max(0, newMatches.length - 1);
        }

        navigateToValue();
    }

    function navigateToValue() {
        // Clear all previous highlights
        clearHighlights();

        if (currentIndex < 0 || currentIndex >= values.length) {
            updateStatus(`Invalid index`);
            return;
        }

        const currentValue = values[currentIndex];

        // Find all current matches on the page (re-search in case DOM changed)
        const currentMatches = findExactMatches(currentValue);

        if (currentMatches.length === 0) {
            updateStatus(`Value "${currentValue}" not found on page`);
            return;
        }

        // Ensure currentSubIndex is valid
        if (currentSubIndex >= currentMatches.length) {
            currentSubIndex = 0;
        }

        // Highlight all matches for current value with different styles
        let currentHighlight = null;
        currentMatches.forEach((match, index) => {
            const span = highlightMatch(match, index === currentSubIndex);
            if (index === currentSubIndex && span) {
                currentHighlight = span;
            }
        });

        // Scroll to the current instance - try multiple methods
        if (currentHighlight) {
            currentHighlight.scrollIntoView({ behavior: "auto", block: "center" });
        } else {
            // Fallback: query the DOM for the highlighted element
            setTimeout(() => {
                const element = document.querySelector(".excel-nav-highlight-current");
                if (element) {
                    element.scrollIntoView({ behavior: "auto", block: "center" });
                }
            }, 50);
        }

        updateStatus();
    }

    function highlightMatch(match, isCurrent) {
        try {
            const range = document.createRange();
            range.setStart(match.node, match.startOffset);
            range.setEnd(match.node, match.endOffset);

            const span = document.createElement("span");
            span.className = isCurrent ? "excel-nav-highlight excel-nav-highlight-current" : "excel-nav-highlight";
            span.textContent = match.value;

            range.deleteContents();
            range.insertNode(span);

            return span;
        } catch (e) {
            console.error("Error highlighting match:", e);
            return null;
        }
    }

    function scrollToCurrentHighlight() {
        const element = document.querySelector(".excel-nav-highlight-current");
        if (element) {
            element.scrollIntoView({ behavior: "auto", block: "center" });
        }
    }

    function clearHighlights() {
        document.querySelectorAll(".excel-nav-highlight").forEach((el) => {
            const text = el.textContent;
            const parent = el.parentNode;
            parent.replaceChild(document.createTextNode(text), el);
            parent.normalize(); // Merge adjacent text nodes
        });
    }

    function clearAll() {
        clearHighlights();
        values = [];
        currentIndex = -1;
        currentSubIndex = 0;
        highlights = [];
        document.getElementById("excel-nav-input").value = "";
        document.getElementById("excel-nav-status-section").style.display = "none";
        document.querySelector("#excel-nav-matches .value-display").textContent = "0";
    }

    function updateStatus(customMessage) {
        if (customMessage) {
            document.getElementById("excel-nav-status").textContent = customMessage;
            document.querySelector("#excel-nav-current .value-display").textContent = "-";
            document.querySelector("#excel-nav-position .value-display").textContent = "0 / 0";
            document.querySelector("#excel-nav-instance .value-display").textContent = "0 / 0";
            return;
        }

        if (values.length === 0) {
            document.getElementById("excel-nav-status").textContent = "No values loaded";
            document.querySelector("#excel-nav-current .value-display").textContent = "-";
            document.querySelector("#excel-nav-position .value-display").textContent = "0 / 0";
            document.querySelector("#excel-nav-instance .value-display").textContent = "0 / 0";
            return;
        }

        const currentValue = values[currentIndex];
        // Get fresh match count from the page
        const currentMatches = findExactMatches(currentValue);
        const matchCount = currentMatches.length;

        document.getElementById("excel-nav-status").textContent = `Loaded ${values.length} value${values.length !== 1 ? "s" : ""}`;
        document.querySelector("#excel-nav-current .value-display").textContent = `"${currentValue}"`;
        document.querySelector("#excel-nav-position .value-display").textContent = `${currentIndex + 1} / ${values.length}`;
        document.querySelector("#excel-nav-instance .value-display").textContent = `${currentSubIndex + 1} / ${matchCount}`;
    }
})();
