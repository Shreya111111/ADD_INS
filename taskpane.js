Office.onReady((info) => {
    if (info.host === Office.HostType.Word) {
        console.log("Unlawc AI Add-in loaded successfully");
        loadSavedPrompts();
        refreshSelectionStatus();
    }
});

const API_ENDPOINT = "/api/anthropic";
const MAX_DOCUMENT_CHARS = 120000;
const MAX_SELECTION_CHARS = 40000;

const SAVED_PROMPTS = {
    drafting: [
        { title: "Draft NDA", prompt: "Draft a comprehensive Non-Disclosure Agreement with standard clauses including definition of confidential information, obligations, exceptions, term, and remedies." },
        { title: "Draft Service Agreement", prompt: "Create a Service Agreement including scope of services, payment terms, deliverables, warranties, indemnification, and termination clauses." },
        { title: "Draft Employment Contract", prompt: "Prepare an Employment Agreement covering position, compensation, benefits, confidentiality, non-compete, termination conditions, and dispute resolution." },
        { title: "Draft Lease Agreement", prompt: "Create a Lease Agreement with property description, term, rent, security deposit, maintenance obligations, and termination provisions." },
        { title: "Draft SHA", prompt: "Draft a Shareholders Agreement including governance, board composition, voting rights, transfer restrictions, drag-along, tag-along, and exit provisions." },
        { title: "Draft Vendor Agreement", prompt: "Prepare a Vendor Agreement with supply terms, quality standards, pricing, payment terms, warranties, liability limitations, and termination rights." }
    ],
    review: [
        { title: "Full Contract Review", prompt: "Conduct a comprehensive legal review of this contract. Identify key terms, obligations, risks, unusual clauses, missing provisions, and recommend changes." },
        { title: "Payment Terms Analysis", prompt: "Analyze all payment-related clauses including amounts, timing, milestones, late fees, currency, and payment conditions. Flag any unfavorable terms." },
        { title: "Liability Review", prompt: "Review all liability, indemnification, and limitation of liability clauses. Assess risk allocation and identify any unlimited liability exposures." },
        { title: "Termination Analysis", prompt: "Analyze termination provisions including grounds for termination, notice periods, cure rights, consequences of termination, and survival clauses." },
        { title: "IP Rights Check", prompt: "Review all intellectual property provisions including ownership, licenses, work-for-hire, restrictions, and IP warranties." },
        { title: "Compliance Check", prompt: "Check compliance with relevant laws and regulations. Identify any legally problematic clauses, missing mandatory provisions, or regulatory gaps." }
    ],
    risk: [
        { title: "Risk Assessment", prompt: "Identify all risks in this document categorized by severity (high/medium/low). For each risk, cite the specific clause and suggest mitigation strategies." },
        { title: "Unfavorable Terms", prompt: "Identify all terms that are unfavorable to my client. Explain why each term is problematic and suggest alternative language." },
        { title: "Hidden Obligations", prompt: "Find all obligations, commitments, and duties imposed on the parties. List them clearly with clause references and flag any unusual or onerous obligations." },
        { title: "Penalty Analysis", prompt: "Identify all penalties, liquidated damages, late fees, and financial consequences in this document. Assess if they are reasonable and enforceable." },
        { title: "Governing Law Issues", prompt: "Analyze governing law, jurisdiction, and dispute resolution clauses. Identify any unfavorable forum selection or procedural disadvantages." },
        { title: "Force Majeure Gaps", prompt: "Review force majeure and other exception clauses. Identify gaps in coverage, excluded events, and notification requirements." }
    ],
    proofreading: [
        { title: "Grammar & Spelling", prompt: "Proofread this document for grammar errors, spelling mistakes, punctuation issues, and typos. Provide corrections with explanations." },
        { title: "Consistency Check", prompt: "Check for inconsistencies in defined terms, capitalization, numbering, cross-references, party names, and formatting throughout the document." },
        { title: "Definition Review", prompt: "Review all defined terms. Check that they are properly capitalized, consistently used, and that all capitalized terms are actually defined." },
        { title: "Cross-Reference Validation", prompt: "Validate all cross-references to sections, clauses, schedules, and exhibits. Identify any broken or incorrect references." },
        { title: "Formatting Cleanup", prompt: "Review formatting for consistency including heading styles, numbering schemes, indentation, spacing, and font usage." },
        { title: "Plain Language Check", prompt: "Identify overly complex language, legalese, archaic terms, and unnecessarily complicated sentences. Suggest simpler alternatives." }
    ],
    summarization: [
        { title: "Executive Summary", prompt: "Provide an executive summary of this document suitable for C-level executives covering key terms, parties, obligations, and important dates." },
        { title: "Key Terms Extract", prompt: "Extract and list all key commercial terms including parties, subject matter, price/fees, duration, deliverables, and critical dates." },
        { title: "Party Obligations", prompt: "Create a table listing all obligations of each party separately, with clause references and deadlines where applicable." },
        { title: "Important Dates", prompt: "Extract all important dates, deadlines, notice periods, and time-sensitive provisions from this document." },
        { title: "Comparison Summary", prompt: "Compare this version with previous versions and summarize what has changed, what has been added, and what has been removed." },
        { title: "One-Page Summary", prompt: "Create a one-page summary covering: parties, purpose, key terms, duration, payment, termination, and major risks." }
    ],
    indianLaw: [
        { title: "Indian Stamps Act Compliance", prompt: "Review this agreement for compliance with the Indian Stamps Act. Specify applicable stamp duty, jurisdiction, and consequences of improper stamping." },
        { title: "Indian Contract Act Analysis", prompt: "Analyze this contract under the Indian Contract Act, 1872. Check for essential elements, void/voidable provisions, and enforceability issues." },
        { title: "CGST/SGST Compliance", prompt: "Review for GST compliance. Check if GST clauses are adequate, tax registration requirements are met, and invoicing provisions comply with GST law." },
        { title: "Companies Act Review", prompt: "Review for compliance with the Companies Act, 2013. Check board approvals, shareholder consents, regulatory filings, and statutory requirements." },
        { title: "FEMA Compliance", prompt: "Analyze this transaction for FEMA compliance. Identify any foreign exchange implications, RBI approval requirements, or reporting obligations." },
        { title: "Labor Law Check", prompt: "Review employment terms for compliance with Indian labor laws including minimum wages, PF/ESI, gratuity, notice periods, and termination obligations." }
    ]
};

const QUICK_ACTIONS = {
    summarize: {
        label: "Summarize",
        scope: "document",
        prompt: "Summarize the document for a busy lawyer.\n\nReturn these sections in order:\n1. Overview\n2. Parties\n3. Commercial terms\n4. Key obligations\n5. Important dates and deadlines\n6. Practical takeaways"
    },
    explain: {
        label: "Explain",
        scope: "document",
        prompt: "Explain the document in plain English for a non-specialist client. Cover what the document does, who the parties are, what each side must do, how money works, how the relationship ends, and any important protections or limitations."
    },
    risks: {
        label: "Find Risks",
        scope: "document",
        prompt: "Find legal, commercial, and drafting risks in the document.\n\nFor each issue include:\n- Severity: High, Medium, or Low\n- Clause or nearest text reference\n- Why it matters\n- A practical mitigation or redraft suggestion"
    },
    simplify: {
        label: "Simplify",
        scope: "selectionPreferred",
        prompt: "Rewrite the text in plain, simple language without changing the legal meaning.\n\nReturn:\n1. Simplified version\n2. Notes on any wording that still needs lawyer review"
    },
    proofread: {
        label: "Proofread",
        scope: "document",
        prompt: "Proofread the document like a legal editor. Find grammar, punctuation, numbering, capitalization, defined-term, cross-reference, formatting, and consistency issues. Return a severity-ranked list and give the correction for each issue."
    },
    obligations: {
        label: "Obligations",
        scope: "document",
        prompt: "Extract all obligations, duties, and commitments from the document. Group them by party. For each obligation include the clause or nearest text reference, action required, trigger, deadline, and consequence if obvious from the text."
    }
};

function switchTab(tabName, button) {
    document.querySelectorAll(".tab-content").forEach((tab) => tab.classList.remove("active"));
    document.querySelectorAll(".tab-btn").forEach((btn) => btn.classList.remove("active"));

    const targetTab = document.getElementById(`tab-${tabName}`);
    if (targetTab) {
        targetTab.classList.add("active");
    }

    if (button) {
        button.classList.add("active");
    }
}

function loadSavedPrompts() {
    const promptsList = document.getElementById("promptsList");
    if (!promptsList) {
        return;
    }

    let html = "";
    for (const [category, prompts] of Object.entries(SAVED_PROMPTS)) {
        prompts.forEach((item) => {
            const encodedPrompt = JSON.stringify(item.prompt)
                .replace(/&/g, "&amp;")
                .replace(/</g, "&lt;")
                .replace(/>/g, "&gt;");

            html += `
                <div class="prompt-item" onclick="usePrompt(${encodedPrompt})">
                    <div class="prompt-category">${escapeHtml(category)}</div>
                    <div class="prompt-title">${escapeHtml(item.title)}</div>
                </div>
            `;
        });
    }

    promptsList.innerHTML = html;
}

function usePrompt(prompt) {
    document.getElementById("chatInput").value = prompt;
    const assistButton = document.querySelector('.tab-btn[data-tab="assist"]');
    switchTab("assist", assistButton);
}

async function quickAction(action) {
    const config = QUICK_ACTIONS[action];
    if (!config) {
        return;
    }

    document.getElementById("chatInput").value = config.prompt;
    await runPromptAction(config);
}

async function askAI() {
    const input = document.getElementById("chatInput").value.trim();
    if (!input) {
        displayResult("Please enter a question or choose one of the quick actions.");
        return;
    }

    await runCustomPrompt(input);
}

async function runCustomPrompt(input) {
    showLoading(true, "Analyzing your selection with Claude...");

    try {
        const selectedText = await getSelectedText();
        const hasSelection = Boolean(selectedText && selectedText.trim());
        const documentText = hasSelection ? "" : await getDocumentText();
        const response = await callAnthropicAPI({
            taskLabel: "Custom request",
            userPrompt: input,
            documentText,
            selectedText,
            useSelection: hasSelection
        });
        displayResult(response);
    } catch (error) {
        displayResult(formatError(error));
    } finally {
        showLoading(false);
    }
}

async function runPromptAction(config) {
    showLoading(true, `Running ${config.label}...`);

    try {
        const selectedText = await getSelectedText();
        const hasSelection = Boolean(selectedText && selectedText.trim());
        const useSelection = config.scope === "selectionPreferred" && hasSelection;
        const documentText = useSelection ? "" : await getDocumentText();

        if (config.scope === "selectionPreferred" && !hasSelection) {
            displayResult("Select some text in the Word document first, then run Simplify again.");
            return;
        }

        const response = await callAnthropicAPI({
            taskLabel: config.label,
            userPrompt: config.prompt,
            documentText,
            selectedText,
            useSelection
        });

        displayResult(response);
    } catch (error) {
        displayResult(formatError(error));
    } finally {
        showLoading(false);
    }
}

async function getDocumentText() {
    return Word.run(async (context) => {
        const body = context.document.body;
        body.load("text");
        await context.sync();
        return truncateForModel(body.text || "", MAX_DOCUMENT_CHARS);
    });
}

async function getSelectedText() {
    return Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.load("text");
        await context.sync();
        return truncateForModel(selection.text || "", MAX_SELECTION_CHARS);
    });
}

async function refreshSelectionStatus() {
    const status = document.getElementById("selectionStatus");
    if (!status) {
        return;
    }

    status.innerHTML = "<strong>Selection context</strong>Checking the current Word selection...";

    try {
        const selectedText = await getSelectedText();
        const trimmed = (selectedText || "").trim();

        if (!trimmed) {
            status.innerHTML = "<strong>Selection context</strong>No selection detected. Your question will use the full document.";
            return;
        }

        const preview = escapeHtml(trimmed.length > 220 ? `${trimmed.slice(0, 220)}...` : trimmed);
        status.innerHTML = `<strong>Selection context</strong>Selected text found. Your next question will use this paragraph or selection first.<br><br>${preview}`;
    } catch (error) {
        status.innerHTML = `<strong>Selection context</strong>${escapeHtml(formatError(error))}`;
    }
}

async function callAnthropicAPI({ taskLabel, userPrompt, documentText, selectedText, useSelection }) {
    const response = await fetch(API_ENDPOINT, {
        method: "POST",
        headers: {
            "Content-Type": "application/json"
        },
        body: JSON.stringify({
            taskLabel,
            userPrompt,
            documentText,
            selectedText,
            useSelection
        })
    });

    const payload = await response.json().catch(() => ({}));
    if (!response.ok) {
        throw new Error(payload.error || `API Error: ${response.status} ${response.statusText}`);
    }

    if (!payload.text) {
        throw new Error("Claude returned an empty response.");
    }

    return sanitizePlainTextResponse(payload.text);
}

function sanitizePlainTextResponse(text) {
    if (!text) {
        return "";
    }

    return text
        .replace(/^#{1,6}\s*/gm, "")
        .replace(/^\s*[-*•]\s+/gm, "")
        .replace(/\*\*(.*?)\*\*/g, "$1")
        .replace(/\*(.*?)\*/g, "$1")
        .replace(/`{1,3}(.*?)`{1,3}/g, "$1")
        .replace(/\r\n/g, "\n")
        .replace(/\n{3,}/g, "\n\n")
        .trim();
}

async function runFeature(featureName) {
    showLoading(true, "Processing with Claude...");

    try {
        let result = "";

        switch (featureName) {
            case "playbook":
                result = await runPlaybook();
                break;
            case "proofread":
                result = await runProofread();
                break;
            case "risk":
                result = await runRiskAnalysis();
                break;
            case "anonymize":
                result = await runAnonymize();
                break;
            case "improve":
                result = await runImproveWriting();
                break;
            case "translate":
                result = await runTranslate();
                break;
            case "fill":
                result = await runFillTemplate();
                break;
            default:
                throw new Error("Unknown feature requested.");
        }

        displayResult(result);
    } catch (error) {
        displayResult(formatError(error));
    } finally {
        showLoading(false);
    }
}

async function runPlaybook() {
    const docText = await getDocumentText();
    const prompt = "Analyze this legal document and perform an automated playbook review.\n\n1. Identify the document type.\n2. Check for missing standard clauses and unusual provisions.\n3. Flag compliance and completeness issues.\n4. Suggest practical redlines.\n\nFormat as:\n- Document Type\n- Compliance Score\n- Key Issues\n- Recommended Redlines";

    return callAnthropicAPI({
        taskLabel: "Automated Playbooks",
        userPrompt: prompt,
        documentText: docText,
        selectedText: "",
        useSelection: false
    });
}

async function runProofread() {
    const docText = await getDocumentText();
    const prompt = "Perform a comprehensive legal proofread of this document.\n\nCheck grammar, spelling, consistency, definitions, cross-references, numbering, formatting, and capitalization.\nRank issues as High, Medium, or Low severity and give a correction for each issue.";

    return callAnthropicAPI({
        taskLabel: "Smart Proofread",
        userPrompt: prompt,
        documentText: docText,
        selectedText: "",
        useSelection: false
    });
}

async function runRiskAnalysis() {
    const docText = await getDocumentText();
    const prompt = "Conduct a comprehensive risk analysis.\n\nFor each risk provide:\n- Severity\n- Clause or nearest reference\n- Why it matters\n- Suggested mitigation\n\nFocus on liability, termination, payment, IP, confidentiality, missing protections, and ambiguous drafting.";

    return callAnthropicAPI({
        taskLabel: "Risk Analysis",
        userPrompt: prompt,
        documentText: docText,
        selectedText: "",
        useSelection: false
    });
}

async function runAnonymize() {
    const docText = await getDocumentText();
    const prompt = "Anonymize this legal document by replacing all identifying information with consistent placeholders.\n\nReplace people, companies, addresses, phone numbers, email addresses, ID numbers, and bank details.\nMaintain consistent placeholders and preserve structure.\nReturn only the anonymized document followed by a short replacement key.";

    const anonymizedText = await callAnthropicAPI({
        taskLabel: "Anonymize",
        userPrompt: prompt,
        documentText: docText,
        selectedText: "",
        useSelection: false
    });

    await Word.run(async (context) => {
        const body = context.document.body;
        body.clear();
        body.insertText(anonymizedText, Word.InsertLocation.start);
        await context.sync();
    });

    return anonymizedText;
}

async function runImproveWriting() {
    const selectedText = await getSelectedText();
    if (!selectedText || !selectedText.trim()) {
        return "Please select some text to improve, then run Improve Writing again.";
    }

    const prompt = "Improve this text for clarity while preserving legal meaning.\n\nReturn:\n1. Improved version\n2. What changed\n3. Any legal phrasing that should still be reviewed manually";

    return callAnthropicAPI({
        taskLabel: "Improve Writing",
        userPrompt: prompt,
        documentText: "",
        selectedText,
        useSelection: true
    });
}

async function runTranslate() {
    const selectedText = await getSelectedText();
    if (!selectedText || !selectedText.trim()) {
        return "Please select text to translate, then run Translate again.";
    }

    const prompt = "Translate this legal text into Hindi.\n\nReturn:\n1. Bilingual output: English | Hindi\n2. Key legal term glossary\n3. Notes on any nuanced wording";

    return callAnthropicAPI({
        taskLabel: "Translate",
        userPrompt: prompt,
        documentText: "",
        selectedText,
        useSelection: true
    });
}

async function runFillTemplate() {
    const docText = await getDocumentText();
    const prompt = "Extract structured data from this source document for template filling.\n\nReturn:\n1. Extracted party details\n2. Dates\n3. Money values\n4. Defined terms\n5. Missing information still needed\n6. A practical template population guide";

    return callAnthropicAPI({
        taskLabel: "Fill Templates",
        userPrompt: prompt,
        documentText: docText,
        selectedText: "",
        useSelection: false
    });
}

function triggerUpload() {
    const input = document.getElementById("wordFileInput");
    if (input) {
        input.click();
    }
}

async function handleWordUpload(event) {
    const file = event.target.files && event.target.files[0];
    if (!file) {
        return;
    }

    try {
        if (!file.name.toLowerCase().endsWith(".docx")) {
            throw new Error("Please upload a .docx Word file.");
        }

        showLoading(true, `Loading ${file.name} into Word...`);
        const base64 = await fileToBase64(file);

        await Word.run(async (context) => {
            const body = context.document.body;
            body.clear();
            body.insertFileFromBase64(base64, Word.InsertLocation.start);
            await context.sync();
        });

        displayResult(`Loaded "${file.name}" into the current document.`);
    } catch (error) {
        displayResult(formatError(error));
    } finally {
        event.target.value = "";
        showLoading(false);
    }
}

function fileToBase64(file) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => {
            const result = typeof reader.result === "string" ? reader.result : "";
            const parts = result.split(",");
            if (parts.length < 2) {
                reject(new Error("Unable to read the uploaded file."));
                return;
            }
            resolve(parts[1]);
        };
        reader.onerror = () => reject(new Error("Unable to read the uploaded file."));
        reader.readAsDataURL(file);
    });
}

function truncateForModel(text, maxChars) {
    if (!text) {
        return "";
    }
    return text.length > maxChars ? `${text.slice(0, maxChars)}\n\n[Truncated for processing]` : text;
}

function showLoading(show, message = "Processing with Claude...") {
    const loading = document.getElementById("loading");
    const loadingMessage = document.getElementById("loadingMessage");
    if (loading) {
        loading.style.display = show ? "block" : "none";
    }
    if (loadingMessage) {
        loadingMessage.textContent = message;
    }
}

function displayResult(text) {
    const resultBox = document.getElementById("result");
    if (!resultBox) {
        return;
    }

    resultBox.innerHTML = `<pre>${escapeHtml(text)}</pre>`;
    resultBox.classList.add("show");
    resultBox.scrollIntoView({ behavior: "smooth", block: "nearest" });
}

function escapeHtml(text) {
    const div = document.createElement("div");
    div.textContent = text;
    return div.innerHTML;
}

function formatError(error) {
    const message = error && error.message ? error.message : "Unknown error";
    if (message.toLowerCase().includes("failed to fetch")) {
        return "Unable to reach the Claude proxy on https://localhost:3000. Start the local server and try again.";
    }
    return `Error: ${message}`;
}

async function insertTextAtCursor(text) {
    return Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.insertText(text, Word.InsertLocation.replace);
        await context.sync();
    });
}

async function addTrackedChange(oldText, newText, author = "Unlawc AI") {
    return Word.run(async (context) => {
        const searchResults = context.document.body.search(oldText);
        searchResults.load("items");
        await context.sync();

        if (searchResults.items.length > 0) {
            const range = searchResults.items[0];
            range.insertComment(`Suggested change by ${author}:\n\nOld: ${oldText}\nNew: ${newText}`);
            await context.sync();
        }
    });
}

// New clause analysis functions for the Prompts section
async function loadSelectedTextForAnalysis() {
    try {
        const selectedText = await getSelectedText();
        const textArea = document.getElementById("analysisInput");
        
        if (!selectedText || !selectedText.trim()) {
            displayResult("No text selected in Word. Please select some text or type/paste content manually.");
            return;
        }
        
        textArea.value = selectedText;
        displayResult("Selected text loaded successfully!");
    } catch (error) {
        displayResult(formatError(error));
    }
}

async function analyzeForClauses() {
    const textInput = document.getElementById("analysisInput");
    const analysisText = (textInput.value || "").trim();
    
    if (!analysisText) {
        displayResult("Please select text in Word, paste content, or type text to analyze.");
        return;
    }
    
    showLoading(true, "Analyzing text and suggesting clauses...");
    
    try {
        const response = await fetch(API_ENDPOINT, {
            method: "POST",
            headers: {
                "Content-Type": "application/json"
            },
            body: JSON.stringify({
                taskLabel: "Clause Analysis",
                userPrompt: "ANALYZE_FOR_CLAUSES",
                documentText: analysisText,
                selectedText: "",
                useSelection: false,
                mode: "clause_analysis"
            })
        });
        
        const payload = await response.json().catch(() => ({}));
        if (!response.ok) {
            throw new Error(payload.error || `API Error: ${response.status}`);
        }
        
        if (!payload.clauses || !Array.isArray(payload.clauses)) {
            throw new Error("Invalid response format from server");
        }
        
        renderClauseSuggestions(payload.clauses);
        showLoading(false);
    } catch (error) {
        displayResult(formatError(error));
        showLoading(false);
    }
}

function renderClauseSuggestions(clauses) {
    const clausesList = document.getElementById("clausesList");
    const clauseResultsSection = document.getElementById("clauseResultsSection");
    
    if (!clausesList) return;
    
    // Store clauses in sessionStorage for later access
    sessionStorage.setItem("currentClauses", JSON.stringify(clauses));
    
    let html = "";
    
    clauses.forEach((clause, index) => {
        const severityClass = `severity-${clause.severity.toLowerCase()}`;
        const clauseId = `clause-${index}`;
        
        html += `
            <div class="clause-card" id="${clauseId}">
                <div class="clause-header">
                    <div class="clause-title">${escapeHtml(clause.title)}</div>
                    <span class="clause-severity ${severityClass}">${clause.severity}</span>
                </div>
                <div class="clause-body">${escapeHtml(clause.text)}</div>
                <div class="clause-reason">
                    <strong>Why:</strong> ${escapeHtml(clause.reason)}
                </div>
                <div class="clause-actions">
                    <button class="action-btn insert" onclick="insertClause(${index}, 'insert')">✓ Insert</button>
                    <button class="action-btn modify" onclick="insertClause(${index}, 'modify')">✎ Modify</button>
                    <button class="action-btn ignore" onclick="ignoreClause(${index})">✕ Ignore</button>
                </div>
            </div>
        `;
    });
    
    clausesList.innerHTML = html;
    clauseResultsSection.style.display = "block";
    clauseResultsSection.scrollIntoView({ behavior: "smooth", block: "start" });
}

async function insertClause(clauseIndex, action) {
    showLoading(true, `Processing clause ${action}...`);
    
    try {
        const clausesJson = sessionStorage.getItem("currentClauses");
        const clauses = clausesJson ? JSON.parse(clausesJson) : [];
        
        if (!clauses[clauseIndex]) {
            throw new Error("Clause not found");
        }
        
        const clause = clauses[clauseIndex];
        let textToInsert = clause.text;
        
        if (action === "modify") {
            const modifiedText = prompt("Modify the clause text:\n\n" + textToInsert);
            if (modifiedText === null) {
                showLoading(false);
                return;
            }
            textToInsert = modifiedText;
        }
        
        await Word.run(async (context) => {
            const body = context.document.body;
            body.insertParagraph(textToInsert, Word.InsertLocation.end);
            await context.sync();
        });
        
        displayResult(`Clause "${clause.title}" ${action === "modify" ? "modified and " : ""}inserted successfully into your document.`);
        
        // Mark as processed
        const clauseCard = document.getElementById(`clause-${clauseIndex}`);
        if (clauseCard) {
            clauseCard.style.opacity = "0.6";
            clauseCard.style.pointerEvents = "none";
        }
    } catch (error) {
        displayResult(formatError(error));
    } finally {
        showLoading(false);
    }
}

function ignoreClause(clauseIndex) {
    const clauseCard = document.getElementById(`clause-${clauseIndex}`);
    if (clauseCard) {
        clauseCard.style.display = "none";
    }
}
