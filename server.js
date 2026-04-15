const fs = require("fs");
const path = require("path");
const https = require("https");
const os = require("os");
const vm = require("vm");

const PORT = 3000;
const ROOT = __dirname;
const ANTHROPIC_ENDPOINT = "https://api.anthropic.com/v1/messages";
const CERT_ROOT = path.join(os.homedir(), ".office-addin-dev-certs");

const MIME_TYPES = {
    ".html": "text/html; charset=utf-8",
    ".js": "application/javascript; charset=utf-8",
    ".json": "application/json; charset=utf-8",
    ".xml": "application/xml; charset=utf-8",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".svg": "image/svg+xml",
    ".css": "text/css; charset=utf-8"
};

function loadServerConfig() {
    const configPath = path.join(ROOT, "config.js");
    const defaults = {
        API_ENDPOINT: ANTHROPIC_ENDPOINT,
        ANTHROPIC_MODEL: "claude-sonnet-4-20250514",
        MAX_TOKENS: 4096
    };

    if (!fs.existsSync(configPath)) {
        return {
            ...defaults,
            ANTHROPIC_API_KEY: process.env.ANTHROPIC_API_KEY || ""
        };
    }

    const sandbox = { window: {} };
    const fileText = fs.readFileSync(configPath, "utf8");
    vm.runInNewContext(fileText, sandbox, { filename: "config.js" });

    return {
        ...defaults,
        ...(sandbox.window.CONFIG || {}),
        ANTHROPIC_API_KEY: process.env.ANTHROPIC_API_KEY || (sandbox.window.CONFIG && sandbox.window.CONFIG.ANTHROPIC_API_KEY) || ""
    };
}

function sendJson(res, statusCode, payload) {
    res.writeHead(statusCode, {
        "Content-Type": "application/json; charset=utf-8",
        "Access-Control-Allow-Origin": "https://localhost:3000",
        "Access-Control-Allow-Methods": "GET,POST,OPTIONS",
        "Access-Control-Allow-Headers": "Content-Type"
    });
    res.end(JSON.stringify(payload));
}

function sendText(res, statusCode, message) {
    res.writeHead(statusCode, { "Content-Type": "text/plain; charset=utf-8" });
    res.end(message);
}

function collectRequestBody(req) {
    return new Promise((resolve, reject) => {
        let body = "";
        req.on("data", (chunk) => {
            body += chunk;
        });
        req.on("end", () => resolve(body));
        req.on("error", reject);
    });
}

let config = loadServerConfig();

function getHttpsOptions() {
    return {
        key: fs.readFileSync(path.join(CERT_ROOT, "localhost.key")),
        cert: fs.readFileSync(path.join(CERT_ROOT, "localhost.crt")),
        ca: fs.readFileSync(path.join(CERT_ROOT, "ca.crt"))
    };
}

function buildAnthropicRequestBody(body) {
    // Handle clause analysis mode differently
    if (body.mode === "clause_analysis") {
        return buildClauseAnalysisPrompt(body);
    }
    
    const scopeLabel = body.useSelection ? "SELECTED TEXT" : "DOCUMENT";
    const scopeText = body.useSelection ? body.selectedText : body.documentText;
    const formattingInstruction = [
        "Formatting requirements:",
        "Generate the legal document in plain text.",
        "Do NOT use Markdown.",
        "Do NOT use symbols like **, *, #, or bullet formatting.",
        "Do not use headings prefixed with #.",
        "Do not use bullets that begin with *, -, or similar symbols.",
        "Use only clean paragraphs and numbered clauses."
    ].join("\n");

    return {
        model: body.model || config.ANTHROPIC_MODEL,
        max_tokens: config.MAX_TOKENS,
        system: [
            "You are Unlawc AI, a legal document assistant for lawyers and legal professionals.",
            "Provide practical, well-structured outputs.",
            "When clause numbers are unavailable, cite the nearest identifiable text.",
            "Do not invent facts that are not present in the supplied material.",
            "When drafting or rewriting legal text, output plain text only with numbered clauses and clean paragraphs.",
            "Do not use Markdown, asterisks, hash symbols, or bullet lists.",
            "Never prefix headings with # and never format emphasis with * or **."
        ].join(" "),
        messages: [
            {
                role: "user",
                content: [
                    `TASK: ${body.taskLabel || "Document analysis"}`,
                    "",
                    `USER INSTRUCTIONS:\n${body.userPrompt || ""}`,
                    "",
                    formattingInstruction,
                    "",
                    `${scopeLabel}:\n${scopeText || "[No text provided]"}`,
                    "",
                    "Return a clear professional answer in plain text only. If structure is needed, use short labels or numbered clauses, not Markdown."
                ].join("\n")
            }
        ]
    };
}

function buildClauseAnalysisPrompt(body) {
    const selectedText = body.documentText || body.selectedText || "";
    
    return {
        model: body.model || config.ANTHROPIC_MODEL,
        max_tokens: config.MAX_TOKENS,
        system: [
            "You are Unlawc AI, specialized in Indian legal documents and clause analysis.",
            "Your task is to analyze selected text and suggest relevant legal clauses that should be added or considered.",
            "Focus on Indian legal requirements, compliance, and best practices.",
            "Return ONLY valid JSON with no additional text or markdown.",
            "You must return a properly formatted JSON object with a 'clauses' array.",
            "Each clause should have: title (string), text (string), severity (High/Medium/Low), reason (string)."
        ].join(" "),
        messages: [
            {
                role: "user",
                content: [
                    "Analyze the following text and suggest relevant legal clauses that should be added to strengthen the agreement under Indian law.",
                    "",
                    "SELECTED TEXT:",
                    selectedText,
                    "",
                    "Based on this text, identify 3-5 key clauses that should be added or considered. Focus on:",
                    "1. Compliance with Indian Contract Act, 1872",
                    "2. Stamp Act and GST compliance requirements",
                    "3. Dispute resolution and governing law",
                    "4. Liability limitations and risk allocation",
                    "5. Specific Indian legal protections (confidentiality, data protection, labor laws if applicable)",
                    "",
                    "Return ONLY a JSON object in this format (no markdown, no extra text):",
                    "{",
                    '  "clauses": [',
                    "    {",
                    '      "title": "Clause Title",',
                    '      "text": "Full clause text in proper legal format",',
                    '      "severity": "High",',
                    '      "reason": "Why this clause is important for Indian law compliance"',
                    "    }",
                    "  ]",
                    "}"
                ].join("\n")
            }
        ]
    };
}

function proxyAnthropic(req, res) {
    return collectRequestBody(req)
        .then((rawBody) => {
            if (!config.ANTHROPIC_API_KEY) {
                sendJson(res, 500, { error: "Anthropic API key is missing. Add it to config.js or ANTHROPIC_API_KEY." });
                return;
            }

            const parsed = JSON.parse(rawBody || "{}");
            const isClauseAnalysis = parsed.mode === "clause_analysis";
            const outboundBody = JSON.stringify(buildAnthropicRequestBody(parsed));
            const url = new URL(config.API_ENDPOINT || ANTHROPIC_ENDPOINT);

            const proxyReq = https.request(
                {
                    protocol: url.protocol,
                    hostname: url.hostname,
                    port: url.port || 443,
                    path: url.pathname,
                    method: "POST",
                    headers: {
                        "Content-Type": "application/json",
                        "Content-Length": Buffer.byteLength(outboundBody),
                        "x-api-key": config.ANTHROPIC_API_KEY,
                        "anthropic-version": "2023-06-01"
                    }
                },
                (proxyRes) => {
                    let responseText = "";
                    proxyRes.on("data", (chunk) => {
                        responseText += chunk;
                    });
                    proxyRes.on("end", () => {
                        let parsedResponse;
                        try {
                            parsedResponse = JSON.parse(responseText || "{}");
                        } catch (error) {
                            sendJson(res, 502, { error: "Invalid response received from Anthropic." });
                            return;
                        }

                        if (proxyRes.statusCode < 200 || proxyRes.statusCode >= 300) {
                            const apiError = parsedResponse.error && parsedResponse.error.message
                                ? parsedResponse.error.message
                                : `Anthropic API Error (${proxyRes.statusCode})`;
                            sendJson(res, proxyRes.statusCode || 502, { error: apiError });
                            return;
                        }

                        const text = Array.isArray(parsedResponse.content)
                            ? parsedResponse.content
                                .filter((item) => item && item.type === "text")
                                .map((item) => item.text)
                                .join("\n\n")
                            : "";

                        if (isClauseAnalysis) {
                            // Parse the JSON response for clause analysis
                            try {
                                const clauseData = JSON.parse(text);
                                if (!clauseData.clauses || !Array.isArray(clauseData.clauses)) {
                                    sendJson(res, 200, {
                                        clauses: [{
                                            title: "Error",
                                            text: "Could not parse clause suggestions. Please try again.",
                                            severity: "High",
                                            reason: "API response format issue"
                                        }]
                                    });
                                } else {
                                    sendJson(res, 200, clauseData);
                                }
                            } catch (parseError) {
                                // If JSON parsing fails, try to extract clauses from text
                                console.error("Failed to parse clause JSON:", parseError);
                                sendJson(res, 200, {
                                    clauses: [{
                                        title: "Analysis Result",
                                        text: text,
                                        severity: "Medium",
                                        reason: "Raw analysis of the selected text"
                                    }]
                                });
                            }
                        } else {
                            sendJson(res, 200, { text });
                        }
                    });
                }
            );

            proxyReq.on("error", (error) => {
                sendJson(res, 502, { error: `Unable to reach Anthropic: ${error.message}` });
            });

            proxyReq.write(outboundBody);
            proxyReq.end();
        })
        .catch((error) => {
            sendJson(res, 400, { error: error.message || "Invalid request payload." });
        });
}

function serveStatic(req, res) {
    const requestPath = req.url === "/" ? "/taskpane.html" : decodeURIComponent(req.url.split("?")[0]);
    if (requestPath === "/config.js") {
        sendText(res, 404, "Not found");
        return;
    }

    const filePath = path.join(ROOT, requestPath.replace(/^\/+/, ""));
    if (!filePath.startsWith(ROOT)) {
        sendText(res, 403, "Forbidden");
        return;
    }

    fs.readFile(filePath, (error, content) => {
        if (error) {
            sendText(res, error.code === "ENOENT" ? 404 : 500, error.code === "ENOENT" ? "Not found" : "Server error");
            return;
        }

        const ext = path.extname(filePath).toLowerCase();
        res.writeHead(200, { "Content-Type": MIME_TYPES[ext] || "application/octet-stream" });
        res.end(content);
    });
}

async function startServer() {
    const httpsOptions = getHttpsOptions();
    const server = https.createServer(httpsOptions, (req, res) => {
        if (!req.url) {
            sendText(res, 400, "Bad request");
            return;
        }

        if (req.method === "OPTIONS") {
            sendJson(res, 200, { ok: true });
            return;
        }

        if (req.url.startsWith("/api/anthropic") && req.method === "POST") {
            config = loadServerConfig();
            proxyAnthropic(req, res);
            return;
        }

        serveStatic(req, res);
    });

    server.listen(PORT, () => {
        console.log(`Unlawc server running at https://localhost:${PORT}`);
    });
}

startServer().catch((error) => {
    console.error("Failed to start server:", error);
    process.exit(1);
});
