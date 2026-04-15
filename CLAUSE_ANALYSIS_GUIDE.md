# Clause Analysis Feature - User & Developer Guide

## Overview
The **Prompts** tab now includes an intelligent clause analysis feature that allows users to select text from their Word document and receive AI-suggested legal clauses based on Indian law compliance.

## User Workflow

### Step 1: Access the Prompts Tab
- Click the **"Prompts"** tab in the Add-in panel

### Step 2: Load or Paste Text
You have two options:
- **Option A**: Select text in Word, then click **"📋 Load Selected Text"** button
- **Option B**: Paste your text directly into the text area

### Step 3: Analyze
- Click **"Analyze & Suggest Clauses"** button
- The AI will analyze your text and suggest relevant clauses

### Step 4: Review Suggestions
The system will show clause cards with:
- **Clause Title** (bold heading)
- **Severity Badge** (Color-coded: Red=High, Orange=Medium, Green=Low)
- **Full Clause Text** (suggested legal language)
- **Reasoning** (why this clause is recommended)

### Step 5: Take Action
For each clause, choose one action:

| Action | What It Does |
|--------|-------------|
| **✓ Insert** | Adds the clause directly to your document |
| **✎ Modify** | Opens a text editor so you can edit before inserting |
| **✕ Ignore** | Hides the clause from view |

## Features

### Intelligence
- **Indian Law Focused**: Analyzes compliance with:
  - Indian Contract Act, 1872
  - Stamp Act requirements
  - GST/Tax compliance
  - Companies Act provisions
  - FEMA regulations
  - Data protection & labor laws

### Severity Levels
- **High** (Red): Critical compliance or risk issues
- **Medium** (Orange): Important for protection but not critical
- **Low** (Green): Recommended best practices

### User Control
- Modify clauses before insertion
- Dismiss unwanted suggestions
- Insert multiple clauses sequentially
- Discard or keep as-is

## Technical Architecture

### Frontend (taskpane.js)
```javascript
loadSelectedTextForAnalysis()   // Gets text from Word
↓
analyzeForClauses()            // Sends to server with mode="clause_analysis"
↓
renderClauseSuggestions()      // Displays clause cards
↓
insertClause() / ignoreClause() // User actions
```

### Backend (server.js)
```
Client Request
↓
proxyAnthropic() [checks mode="clause_analysis"]
↓
buildClauseAnalysisPrompt()    // Creates specialized prompt
↓
Anthropic Claude API           // Processes with legal analysis
↓
JSON Response [parsed]         // Extracts clauses
↓
Sends to Client
```

### API Response Format
```json
{
  "clauses": [
    {
      "title": "Confidentiality Clause",
      "text": "Full legal clause text here...",
      "severity": "High",
      "reason": "Why this clause is important for Indian law"
    },
    ...
  ]
}
```

## Implementation Details

### New Functions Added

#### taskpane.js
- `loadSelectedTextForAnalysis()` - Loads Word selection into textarea
- `analyzeForClauses()` - Triggers analysis via API
- `renderClauseSuggestions(clauses)` - Renders clause cards with styling
- `insertClause(index, action)` - Inserts/modifies clause in document
- `ignoreClause(index)` - Hides clause from UI

#### server.js
- `buildClauseAnalysisPrompt(body)` - Creates clause analysis prompt
- Modified `proxyAnthropic()` - Routes clause analysis requests
- JSON parsing & fallback error handling

### CSS Classes Added (taskpane.html)
- `.clause-card` - Main container for each suggestion
- `.clause-header` - Title + severity badge
- `.clause-title` - Clause name
- `.clause-severity` - Severity badge (High/Medium/Low)
- `.clause-body` - Full clause text
- `.clause-reason` - Why this clause matters
- `.clause-actions` - Button group (Insert/Modify/Ignore)
- `.action-btn` - Individual action buttons
- `.severity-high`, `.severity-medium`, `.severity-low` - Color coding

## Configuration

### Clause Analysis Prompt (in server.js)
The system prompt instructs Claude to:
1. Analyze selected text for compliance issues
2. Suggest 3-5 key clauses
3. Focus on Indian legal requirements
4. Return data as JSON only (no markdown)
5. Include practical reasoning for each suggestion

### Supported Analysis Topics
- Contract compliance
- Liability and indemnification
- Payment terms and GST
- Dispute resolution
- IP protection
- Confidentiality
- Termination clauses
- Government mandates specific to India

## Error Handling
- **No text**: Prompts user to select or paste text
- **Invalid JSON response**: Falls back to showing raw analysis
- **Missing clauses field**: Shows error message
- **API failures**: Displays error in result box

## Future Enhancements
- Save clause suggestions as templates
- AI-recommended clause modifications
- Batch insert multiple clauses
- Custom clause library
- Clause comparison with previous versions
- Export clause analysis as PDF

## Testing Checklist
- [ ] Select text in Word and load it
- [ ] Analyze sample text and see suggestions
- [ ] Click Insert on a clause
- [ ] Click Modify and change clause text
- [ ] Insert modified clause and verify in Word
- [ ] Click Ignore and verify clause hides
- [ ] Paste different types of legal content and analyze
- [ ] Verify severity color coding displays correctly
- [ ] Test with Indian law-specific scenarios

## Support
For issues or suggestions:
1. Check the browser console for JavaScript errors
2. Verify Anthropic API key is configured
3. Ensure HTTPS server is running (https://localhost:3000)
4. Check that Claude model supports JSON mode
