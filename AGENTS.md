# Project Title

Local Microsoft Word VSTO Add-in for AI-Assisted Editing via OpenRouter

# Project Goal

Build a production-quality Microsoft Word COM/VSTO Add-in for Windows desktop Word that can read text from the active local Word document, send the text to OpenRouter for AI-assisted editing, and then present or apply the returned edits back into the document.

The add-in must be designed for local personal use first, with a clean architecture that can later be extended into a more advanced academic writing assistant.

## Primary Use Case

1. User opens a local `.docx` file in Microsoft Word.
2. User selects text or chooses to process the whole document or current paragraph.
3. User clicks a ribbon button such as `Improve Academic Writing`.
4. The add-in sends the relevant text plus instructions to OpenRouter.
5. The add-in shows the result in a review UI.
6. The user can insert, replace, append, or copy the AI result into the Word document.

# Important Context

- This project is not a Word web add-in.
- This project is specifically a VSTO / COM-style Word add-in using C# and .NET Framework / Visual Studio Tools for Office.

## Target Environment

- Windows 10 or Windows 11
- Microsoft Word Desktop
- Visual Studio with Office development tools
- User is the main operator on their own local machine

Microsoft documents that VSTO add-ins can automate Office, extend application features, and customize the Office UI, and Visual Studio provides Word VSTO add-in project templates for this purpose.

# Core Product Vision

The add-in should feel like a real desktop Word productivity tool, not a demo.

It should:

- integrate into the Word ribbon
- work on local documents currently opened in Word
- support academic and professional editing workflows
- use a safe and traceable edit pipeline
- be robust against Word crashes, API failures, and malformed responses
- avoid destructive edits by default
- be easy to configure for different OpenRouter models

# Non-Goals for Version 1

Do not build all advanced features immediately.

Version 1 should not include:

- automatic background scanning of entire folders
- file system crawling outside Word
- OCR
- citation verification against the internet
- track changes reverse engineering beyond practical Word object model use
- multi-user sync
- cloud file storage
- document indexing database
- user login system
- enterprise deployment portal

These may be considered later.

# High-Level Functional Requirements

## 1. Word Ribbon Integration

Create a custom ribbon tab or ribbon group with clear buttons.

### Minimum Buttons

- Improve Writing
- Academic Rewrite
- Shorten
- Expand
- Grammar Fix
- Custom Prompt
- Review Result
- Replace Selection
- Insert Below
- Settings

### Optional Extra Buttons

- Summarize Selection
- Convert to Bullet Points
- Convert to Formal Tone
- Reviewer Response Draft
- Thesis Style Rewrite

## 2. Input Scope Options

The add-in must support these input scopes:

- current selection
- current paragraph
- current page if feasible
- whole document, with guardrails
- user-selected text from a task pane textbox if needed

### Default Behavior

- if text is selected, operate on the selection
- if no text is selected, show a prompt asking whether to use current paragraph or whole document

## 3. Output Modes

Support these output modes:

- preview only
- replace current selection
- insert below selection
- insert in a new document
- copy result to clipboard

### Default Behavior

- preview first
- explicit user approval before replacing text

## 4. Prompt Modes

The add-in must support predefined task modes:

- grammar correction
- academic polishing
- concise rewrite
- expand with clarity
- formal tone
- reviewer response tone
- simplify language
- convert paragraph to structured bullets

Also support:

- custom free-text instruction entered by the user

## 5. OpenRouter Integration

The add-in must use OpenRouter, not OpenAI direct endpoints.

OpenRouter integration requirements:

- endpoint base must be configurable
- model name must be configurable
- API key must be configurable
- support OpenAI-compatible chat completion request shape
- support optional OpenRouter headers if configured
- parse normalized chat completion output
- handle provider/model failures gracefully

OpenRouter documents that its API is OpenAI-compatible and that chat completion requests can be sent in OpenAI-style format.

## 6. Safe Editing Behavior

The add-in must be conservative.

### Default Workflow

1. Read source text.
2. Send source text + instructions to model.
3. Show returned text in a review pane.
4. User chooses how to apply it.

Do not replace document text automatically without explicit user action.

## 7. Error Handling

The add-in must gracefully handle:

- no active document
- empty selection
- very large selection
- no internet connection
- invalid API key
- OpenRouter timeout
- malformed model response
- Word COM exceptions
- serialization errors
- settings missing
- document locked / protected

## 8. Logging

Implement local logging for diagnostics.

Log:

- timestamps
- action type
- selected scope
- model used
- token or estimated text length metadata if available
- request success/failure
- exception details
- truncated request/response metadata only

Do not log full sensitive document text by default.

Provide a debug mode to allow fuller logs if explicitly enabled.

# Required Architecture

## Solution Structure

Use a clean layered architecture with separation of concerns.

### Suggested Project Structure

```text
WordAiAddin
  ThisAddIn.cs
  Ribbon/
    AiRibbon.cs
    AiRibbon.Designer.cs
  TaskPane/
    ReviewPaneControl.cs
    SettingsControl.cs
  Services/
    WordDocumentService.cs
    SelectionService.cs
    PromptBuilderService.cs
    OpenRouterClient.cs
    ResponseParserService.cs
    EditApplicationService.cs
    SettingsService.cs
    LoggingService.cs
  Models/
    AiRequestOptions.cs
    AiPromptMode.cs
    AiResult.cs
    DocumentContext.cs
    AppSettings.cs
    OperationResult.cs
  Infrastructure/
    HttpClientFactory.cs
    SecureStorage.cs
  Utilities/
    TextCleaner.cs
    WordInteropHelpers.cs
    UiThreadHelpers.cs
```

## Core Design Principles

- keep Word interop isolated from networking logic
- keep prompt construction isolated from UI
- keep API client isolated from Word
- make task pane reusable across commands
- ensure each ribbon command is thin and delegates to services
- avoid duplicating Word COM access code
- centralize configuration and error handling

# Detailed Feature Specification

## A. Ribbon UI Specification

### Ribbon Group Name

Suggested group name:

`AI Writing Assistant`

### Ribbon Buttons

Each button should call a command handler that routes into a common pipeline.

#### Improve Writing

Purpose:
Improve clarity, grammar, structure, and readability while preserving meaning and approximate length.

#### Academic Rewrite

Purpose:
Rewrite in polished academic style suitable for thesis, journal, or formal research writing.

Special instructions:

- preserve technical meaning
- do not invent citations
- do not add references unless explicitly requested
- improve coherence and formal tone

#### Shorten

Purpose:
Condense the text while retaining key meaning.

#### Expand

Purpose:
Expand text with clearer explanation and smoother transitions without hallucinating facts.

#### Grammar Fix

Purpose:
Correct grammar, punctuation, spelling, and sentence flow.

#### Custom Prompt

Purpose:
Open dialog or task pane input to accept user instruction.

#### Review Result

Purpose:
Open or focus the review pane showing last generated result and source snippet.

#### Replace Selection

Purpose:
Apply the last approved AI output to the original selection.

#### Insert Below

Purpose:
Insert AI output below the selection or paragraph without replacing source text.

#### Settings

Purpose:
Open settings pane or dialog.

## B. Task Pane / Review Pane Specification

The task pane is central to usability.

### Review Pane Must Show

- action name
- model used
- source preview
- generated preview
- status message
- buttons for:
  - Replace Selection
  - Insert Below
  - Copy
  - Retry
  - Cancel
- optional diff view later

### Behavior

- after an AI call completes, focus the review pane
- display loading indicator while waiting
- display failures clearly
- keep the last result in memory for the session
- do not discard source context until user closes or new request replaces it

### Nice-to-have

- split view: original vs revised
- inline highlighting of changed sentences
- character count and word count

## C. Settings Specification

Create a local settings system.

### Required Settings

- OpenRouter API Key
- OpenRouter Base URL
- default model
- HTTP timeout seconds
- max input characters
- default mode
- optional app/site headers
- temperature
- top_p if used
- max tokens if supported by selected model
- debug logging on/off

### OpenRouter Defaults

Recommended defaults:

- Base URL: `https://openrouter.ai/api/v1`
- Chat completions path: `/chat/completions`
- optional headers:
  - `HTTP-Referer`
  - `X-Title`

OpenRouter documents these optional app-identification headers and OpenAI-compatible usage.

### Secret Handling

API key must not be hardcoded.

Preferred order:

1. Windows Credential Manager or DPAPI-protected local storage
2. encrypted user-scoped config
3. fallback plain local config only for development, with warnings

### Settings UX

- allow test connection button
- allow model name edit
- allow reset to defaults
- validate required fields before save

## D. OpenRouter API Specification

### Required Request Shape

Use OpenAI-compatible chat completion JSON.

Minimum request structure:

- model
- messages
- temperature if needed
- max_tokens if needed

Messages should usually include:

- system message with behavioral constraints
- user message with instructions + source text

### Required Headers

- `Authorization: Bearer <OPENROUTER_API_KEY>`
- `Content-Type: application/json`

Optional if configured:

- `HTTP-Referer`
- `X-Title`

### Response Parsing

Expect an OpenAI-compatible shape with:

- `choices`
- `choices[0].message.content`

OpenRouter documents normalized OpenAI-style response formatting for chat completions.

### Robustness Rules

- validate choices exists
- validate first choice exists
- validate message content is non-empty
- guard against nulls
- surface provider error bodies when available
- handle rate limits and transient failures
- support cancellation tokens
- support request timeout

### Model Flexibility

Do not hardcode a single provider model.

Allow user to enter any valid OpenRouter model string, for example:

- `openai/gpt-4.1`
- `anthropic/claude-*`
- `google/gemini-*`
- or any model string the user wants to try through OpenRouter

Do not assume one model's quirks.
Keep client generic.

## E. Prompt Engineering Specification

Prompting must be centralized in a `PromptBuilderService`.

### System Prompt Rules

The system prompt should instruct the model to:

- preserve meaning
- avoid hallucinating facts
- avoid inventing citations, references, equations, tables, or data
- keep names, numbers, and technical terms unchanged unless user explicitly requests otherwise
- return plain revised text only unless a structured mode explicitly asks for something else
- avoid commentary like "Here is the revised version"

### User Prompt Template

The user prompt should contain:

- task mode
- style instructions
- optional custom instruction
- source text clearly delimited

Example logical template:

```text
Task: Academic Rewrite

Constraints: preserve meaning, do not add citations, improve clarity, maintain paragraph structure unless needed

Text to revise: [content]
```

### Mode-Specific Prompting

Each button must map to a well-defined prompt profile.

#### Improve Writing

- improve flow, grammar, readability
- preserve tone and meaning
- minimal content expansion

#### Academic Rewrite

- formal scholarly tone
- better transitions
- preserve technical content
- do not fabricate literature context

#### Shorten

- reduce verbosity
- preserve key ideas
- no bullet points unless source already is bullets

#### Expand

- clarify and elaborate carefully
- do not invent facts
- keep original intent

#### Grammar Fix

- minimal rewrite
- fix grammar and punctuation only

#### Custom Prompt

- prepend safety constraints
- then pass user custom instruction

## F. Word Document Handling Specification

Create a dedicated `WordDocumentService`.

### Required Capabilities

- get active document
- get current selection text
- get current paragraph text
- replace selection text
- insert text below selection
- create new document with result
- safely collapse selection after insertion
- preserve reasonable formatting where possible

### Formatting Rules

Version 1 formatting strategy:

- preserve plain text content first
- basic paragraph fidelity preferred
- do not attempt full rich-text semantic preservation in first iteration
- if replacing selected rich text becomes unstable, start with text replacement and document known limitations

### Guardrails

- warn if selection is too long
- warn if whole document exceeds size threshold
- allow chunking later, but do not silently chunk in a way that breaks meaning without user awareness

### Protected Documents

If document is protected or read-only:

- preview still works
- application of edits should be blocked with clear message

## G. Apply Edits Strategy

There are multiple ways to apply edits. Implement in this order of priority.

### Version 1

- Replace selected text with revised text
- Insert revised text below selected text
- Copy revised text to clipboard
- Open revised text in new document

### Version 1.5

- Side-by-side original and revised sections
- Add revised text as Word comment
- Use Word Track Changes if feasible and stable

### Version 2

- Sentence-level diff application
- Paragraph-level structured edit operations
- selective accept/reject edits inside pane

## H. Threading and Responsiveness

Word add-ins must remain responsive.

### Requirements

- do not block the UI thread during HTTP requests
- use async networking where possible
- marshal Word COM interactions carefully onto the correct thread when needed
- disable action buttons during active request
- support cancel current request

### Show Visible Progress State

- Preparing text
- Sending request
- Waiting for model
- Rendering result
- Ready to apply

## I. Security and Privacy Requirements

This is very important.

### Data Handling

The add-in reads content from local Word documents and sends selected content to OpenRouter for model processing. This must be transparent in the UI.

### Privacy UX

Before first use:

- show notice that selected document text is transmitted to the configured AI provider through OpenRouter
- require user acknowledgment

### Secrets

- API key must never be hardcoded in source
- do not write API key to logs
- do not expose API key in UI after save except masked display

### Logging

Default logging policy:

- do not persist full document text
- store only diagnostics and small previews if debug enabled

### Secure Storage

Use best practical Windows local secret storage mechanism available for a desktop app.

## J. Error Messages and UX Language

Error messages should be human-readable.

Examples:

- "No active Word document found."
- "Please select some text first, or choose Current Paragraph."
- "OpenRouter API key is missing. Open Settings to configure it."
- "The request timed out. Please retry or reduce the selected text length."
- "The model returned an empty response."
- "This document is read-only, so the result can be previewed but not inserted."

Avoid raw stack traces in normal UI.
Detailed exceptions go to logs.

## K. Technical Stack Requirements

### Preferred Stack

- C#
- Visual Studio
- VSTO Word Add-in project template
- .NET Framework compatible with VSTO tooling in Visual Studio
- HttpClient for API communication
- JSON serialization with either:
  - `System.Text.Json` if project compatibility allows, or
  - `Newtonsoft.Json` if simpler for framework compatibility

### UI

- Ribbon designer for Word ribbon
- Custom task pane using WinForms user control first
- WPF only if there is a strong reason

### Why WinForms First

For a VSTO desktop add-in, WinForms task panes are straightforward and stable.

## L. Required Development Phases

### Phase 1: Foundation

Deliver:

- Word VSTO project created successfully
- custom ribbon appears in Word
- settings dialog/pane
- API key saved securely
- test connection to OpenRouter
- simple command: send selected text and show returned text in pane

### Phase 2: Editing Workflow

Deliver:

- predefined prompt modes
- review pane
- replace selection
- insert below
- copy result
- improved error handling
- session state for last result

### Phase 3: Quality and Stability

Deliver:

- robust logging
- timeout/cancellation
- read-only/protected document handling
- long text guardrails
- basic telemetry diagnostics local only
- polished UX

### Phase 4: Academic Enhancements

Deliver:

- thesis/journal writing presets
- reviewer response mode
- concise vs formal presets
- paragraph preservation improvements
- optional comments/track-changes style workflow

## M. Testing Requirements

### Manual Test Cases

Codex should produce a test checklist and make the application easy to test manually.

Minimum manual tests:

#### Word Integration

- Word opens with add-in loaded
- ribbon appears correctly
- task pane opens/closes
- add-in survives opening multiple documents

#### Selection Handling

- selected text can be read correctly
- empty selection shows friendly prompt
- multi-paragraph selection works
- very long selection triggers guardrail

#### API

- valid key succeeds
- invalid key shows clean error
- no internet shows clean error
- timeout shows clean error
- empty model response handled

#### Edit Application

- replace selection works
- insert below works
- copy works
- new document works

#### Settings

- settings save/reload correctly
- masked API key display
- test connection works
- invalid base URL blocked

#### Stability

- repeated use in one session
- switching between documents
- document closed during request
- task pane reopened after failure

### Suggested Automated Testing

Full Office UI automation is difficult, but non-interop services should still be testable.

Create unit-test-friendly logic for:

- prompt building
- response parsing
- settings validation
- request object creation
- text cleaning
- error mapping

## N. Coding Standards

Codex should follow these standards:

- use meaningful class names
- keep methods short
- avoid putting business logic in ribbon event handlers
- use dependency injection patterns where practical, even if lightweight
- comment non-obvious Word interop behavior
- centralize constants
- avoid magic strings
- dispose HTTP resources properly
- use cancellation tokens for API calls
- use `ConfigureAwait(false)` carefully in non-UI layers
- guard Word COM object access carefully
- do not swallow exceptions silently

## O. Required Deliverables from Codex

Codex should produce:

- Complete VSTO Word add-in solution
- Readable source code with folder organization
- `README.md` with:
  - prerequisites
  - how to run
  - how to configure OpenRouter
  - how to test
- `SETUP.md` with:
  - Visual Studio prerequisites
  - Office prerequisites
  - trust center notes if relevant
  - build and debug steps
- `AGENTS.md` compliance notes explaining how architecture maps to this spec
- sample settings template, but without real secrets
- basic screenshots if possible
- known limitations list

## P. Explicit Implementation Constraints

Codex must respect these:

- use OpenRouter, not OpenAI direct API
- do not hardcode secrets
- do not auto-edit without user confirmation by default
- do not implement unsafe filesystem scanning
- do not require cloud storage integration
- do not assume Office web add-in model
- do not replace the whole document silently
- do not fabricate citations or references in prompts
- do not build a prototype that only works in a console app
- do not place all logic inside `ThisAddIn.cs`

## Q. Suggested Initial Command Flow

The first end-to-end command to implement should be:

`Improve Writing` flow

1. User selects text in Word.
2. User clicks `Improve Writing`.
3. Add-in reads selected text.
4. Add-in builds prompt.
5. Add-in sends chat completion request to OpenRouter.
6. Add-in parses returned revised text.
7. Add-in opens review pane showing original and revised text.
8. User clicks `Replace Selection` or `Insert Below`.

This should be the first working milestone.

## R. Suggested OpenRouter Client Behavior

The `OpenRouterClient` should:

- accept settings object
- build OpenAI-compatible request JSON
- send request to configured base URL + path
- add bearer auth header
- optionally add `HTTP-Referer` and `X-Title`
- deserialize response
- return a normalized internal `AiResult`
- return useful structured errors

### Internal Normalized Result Example Fields

- `Success`
- `OutputText`
- `RawResponseSnippet`
- `ErrorCode`
- `ErrorMessage`
- `ModelUsed`
- `ProviderUsed` if available

## S. Long Text Strategy

Version 1 should not try to be too smart.

### Rules

- if text exceeds configured safe limit, show a warning
- offer:
  - cancel
  - continue anyway
  - summarize instead
- document chunking may be added later, but must preserve ordering and not silently merge disconnected sections

## T. Academic Writing Presets for Future Expansion

Because this tool is meant to help with research writing, design it so these can be added later easily:

- Thesis Style
- Journal Style
- Reviewer Response
- Cover Letter
- Abstract Refinement
- Discussion Polishing
- Methodology Formalization
- Simpler English for clarity
- Stronger academic tone
- No em dash style preference

The prompt builder should make adding these trivial.

## U. Suggested User Experience Copy

Examples of labels:

- "Revise selected text with AI"
- "Preview before applying changes"
- "Your selected text will be sent to the configured OpenRouter model"
- "No text selected. Choose Current Paragraph or cancel."

Make UX calm and professional, suitable for academic use.

## V. Known Challenges to Anticipate

Codex should design around these challenges:

- Word COM interop can be fragile if accessed carelessly
- VSTO generally aligns with .NET Framework-era Office tooling
- async + UI + COM requires care
- preserving rich Word formatting perfectly is hard
- large document edits can feel slow
- some models may return extra commentary unless prompts are strict
- API/network failures must not damage document state

Microsoft's VSTO documentation emphasizes Word/Office object model access and the generated add-in class lifecycle, while Office Add-ins are a separate web technology stack, so the implementation should remain squarely within the VSTO model here.

## W. Acceptance Criteria

The project is considered successful when all of the following are true:

- The add-in loads in desktop Word on Windows.
- A custom ribbon is visible.
- User can configure OpenRouter API key and model.
- User can select text and send it to OpenRouter.
- The result is shown in a review pane.
- User can replace the selection with the revised text.
- User can insert the revised text below instead.
- Errors are handled cleanly.
- No secrets are hardcoded.
- Code is organized into services and not tightly coupled.

## X. Final Instruction to Codex

Build this as if it will become a serious academic desktop writing assistant for Microsoft Word.

Prioritize:

- correctness
- safety
- maintainability
- clean architecture
- a working end-to-end editing loop
- good UX for local document editing

Do not optimize for quick hacks.
Do not collapse the architecture into one file.
Deliver a clean first version that can be extended confidently.


# Milestones and Validation Plan

The project must be developed in controlled milestones.  
At the end of each milestone, the developer must stop, verify the required functionality, and confirm that the milestone is stable before moving to the next one.

The goal is to avoid building too many layers on top of an unstable Word/VSTO foundation.

## Milestone 0. Environment and Project Bootstrap

### Objective
Set up the development environment and create a working Word VSTO add-in project that loads correctly in Microsoft Word.

### Required Work
- Create the Visual Studio solution for a Microsoft Word VSTO Add-in.
- Confirm the add-in loads into desktop Word without errors.
- Confirm the generated `ThisAddIn` lifecycle works properly.
- Set up the initial folder structure:
  - `Ribbon/`
  - `TaskPane/`
  - `Services/`
  - `Models/`
  - `Infrastructure/`
  - `Utilities/`
- Add a basic `README.md` and `SETUP.md`.
- Add placeholder logging initialization.
- Ensure project references and NuGet packages are clean and minimal.

### Exit Criteria
- The add-in launches with Word.
- No load-time exception occurs.
- The solution builds successfully in Visual Studio.
- The project structure matches the architecture plan.

### What Must Be Tested
- Build the solution successfully.
- Start debugging and confirm Word opens with the add-in loaded.
- Close and reopen Word to ensure the add-in still loads.
- Verify no trust-center or manifest-related error appears.
- Verify the project can be rebuilt cleanly after closing Word.

---

## Milestone 1. Ribbon Foundation

### Objective
Create the ribbon UI and confirm Word command integration works reliably.

### Required Work
- Create a custom ribbon group or tab named `AI Writing Assistant`.
- Add these buttons at minimum:
  - `Improve Writing`
  - `Review Result`
  - `Settings`
- Connect each button to a lightweight handler.
- For now, handlers may show placeholder dialogs or status messages.
- Keep ribbon code thin and avoid business logic inside the ribbon class.

### Exit Criteria
- The ribbon appears correctly in Word.
- Each button can be clicked without crashing Word.
- Button click events are routed correctly.

### What Must Be Tested
- Ribbon is visible in a new blank document.
- Ribbon is visible in an existing `.docx` document.
- Each button click executes the expected placeholder action.
- Reopen Word and verify ribbon still appears.
- Switch between multiple documents and verify ribbon remains stable.

---

## Milestone 2. Task Pane Foundation

### Objective
Create a custom task pane that will later host the review and settings UI.

### Required Work
- Create a WinForms-based custom task pane.
- Make the pane open from the ribbon.
- Add placeholder UI fields for:
  - source text
  - generated text
  - status
  - `Replace Selection`
  - `Insert Below`
  - `Copy`
- Add methods to show, hide, and focus the pane.
- Keep pane creation centralized and reusable.

### Exit Criteria
- The task pane opens and closes reliably.
- The pane can be shown repeatedly without duplicate pane issues.
- The add-in can focus the pane programmatically.

### What Must Be Tested
- Open pane from ribbon.
- Close and reopen pane multiple times.
- Verify no duplicate panes are created unintentionally.
- Open multiple Word documents and verify pane behavior remains stable.
- Confirm placeholder controls render properly.

---

## Milestone 3. Word Document Access Layer

### Objective
Implement safe document and selection access through a dedicated service layer.

### Required Work
- Create `WordDocumentService`.
- Implement:
  - get active document
  - get selected text
  - get current paragraph text
  - replace selected text
  - insert text below selection
  - create new document with text
- Add guardrails for:
  - no active document
  - empty selection
  - protected/read-only document
- Keep Word interop inside service classes.

### Exit Criteria
- The add-in can read selection text correctly.
- The add-in can replace selected text safely.
- The add-in can insert generated text below the selection.
- Failures are handled with clear UI messages.

### What Must Be Tested
- Select one sentence and retrieve it correctly.
- Select multiple paragraphs and retrieve them correctly.
- Try with no selection and verify friendly message.
- Replace selected text and confirm correct replacement.
- Insert below selected text and confirm placement.
- Open a read-only or protected document and verify preview works but edit actions are blocked.
- Open a blank document and verify no crash occurs.

---

## Milestone 4. Settings and Secure Configuration

### Objective
Implement local configuration and secure storage for OpenRouter connectivity.

### Required Work
- Create `AppSettings` model and `SettingsService`.
- Add settings UI for:
  - OpenRouter API key
  - base URL
  - model
  - timeout
  - max input size
  - optional headers
  - debug logging toggle
- Mask the API key in UI.
- Store secrets securely using preferred local secure storage.
- Add validation for required settings.
- Add reset-to-defaults support.

### Exit Criteria
- Settings can be saved and reloaded across sessions.
- API key is not hardcoded.
- Invalid configuration is blocked with clear guidance.

### What Must Be Tested
- Save settings and restart Word, then verify they persist.
- Verify masked API key display.
- Enter invalid base URL and confirm validation error.
- Leave required fields empty and confirm save is blocked.
- Reset settings and confirm defaults are restored.
- Confirm API key is not printed in logs.

---

## Milestone 5. OpenRouter Connectivity

### Objective
Implement a working OpenRouter client with robust request and response handling.

### Required Work
- Create `OpenRouterClient`.
- Build OpenAI-compatible chat completion request objects.
- Send requests to configured OpenRouter endpoint.
- Add required headers:
  - `Authorization`
  - `Content-Type`
- Add optional headers if configured:
  - `HTTP-Referer`
  - `X-Title`
- Parse response safely from:
  - `choices[0].message.content`
- Implement timeout, cancellation, and structured error handling.
- Add a `Test Connection` action.

### Exit Criteria
- The add-in can successfully call OpenRouter with a test prompt.
- Common API failures are surfaced cleanly.
- Empty or malformed responses do not crash the add-in.

### What Must Be Tested
- Test connection with valid API key.
- Test connection with invalid API key.
- Test connection with no internet.
- Test connection with wrong base URL.
- Simulate timeout and verify clear error.
- Verify structured parsing of normal responses.
- Verify malformed or empty response is handled gracefully.

---

## Milestone 6. Prompt Builder and First AI Flow

### Objective
Implement the first true AI-assisted editing workflow using selected text.

### Required Work
- Create `PromptBuilderService`.
- Implement prompt template for `Improve Writing`.
- Add system prompt and user prompt structure.
- Read selected text from Word.
- Send selected text to OpenRouter.
- Receive the revised text.
- Show the result in the review pane.
- Do not auto-apply the result.

### Exit Criteria
- The user can select text, click `Improve Writing`, and see revised text in the review pane.
- The response is clean text, not chatty assistant commentary.
- Prompt construction is centralized and reusable.

### What Must Be Tested
- Select short text and run `Improve Writing`.
- Select a long paragraph and run `Improve Writing`.
- Verify original text is shown in preview.
- Verify revised text is shown in preview.
- Verify the model does not return unwanted commentary in most cases.
- Verify empty response path still works safely.
- Verify task pane updates correctly after response completes.

---

## Milestone 7. Apply Result Actions

### Objective
Allow the user to safely apply AI-generated output back into Word.

### Required Work
- Connect review pane buttons to application logic.
- Implement:
  - `Replace Selection`
  - `Insert Below`
  - `Copy to Clipboard`
  - `Open in New Document`
- Preserve the correct source-target relationship for the last generated result.
- Prevent applying a result if the original context is invalid or missing.

### Exit Criteria
- The user can preview and then apply the output in multiple ways.
- No destructive edit occurs without explicit user action.
- Clipboard and new-document flow work reliably.

### What Must Be Tested
- Generate a result, then replace selection.
- Generate a result, then insert below.
- Generate a result, then copy to clipboard.
- Generate a result, then open in new document.
- Try applying without a valid last result and verify friendly error.
- Change document after generation and verify behavior remains safe.
- Confirm no unintended silent replacement happens.

---

## Milestone 8. Multiple Prompt Modes

### Objective
Expand beyond the first mode into a reusable prompt-mode system.

### Required Work
- Add support for:
  - `Academic Rewrite`
  - `Shorten`
  - `Expand`
  - `Grammar Fix`
  - `Custom Prompt`
- Represent modes through a model or enum such as `AiPromptMode`.
- Route all command buttons through a common command pipeline.
- Support user-entered custom instruction safely.

### Exit Criteria
- All core prompt modes work through one reusable architecture.
- New prompt modes can be added without rewriting the whole flow.

### What Must Be Tested
- Each mode runs successfully on the same selected text.
- `Grammar Fix` produces minimal rewrite.
- `Shorten` reduces verbosity.
- `Expand` adds clarity without obvious hallucination.
- `Academic Rewrite` raises formality.
- `Custom Prompt` accepts free-text instruction and returns result.
- Switching between modes in one session remains stable.

---

## Milestone 9. Guardrails, Errors, and Resilience

### Objective
Make the add-in safe and reliable under normal failure conditions.

### Required Work
- Add long-text guardrails.
- Add warnings for oversized selections.
- Add retry support.
- Add request cancellation support.
- Improve messaging for:
  - no document
  - no selection
  - protected document
  - timeout
  - invalid response
  - missing settings
- Ensure buttons are disabled during in-flight requests where appropriate.

### Exit Criteria
- The add-in behaves predictably under errors.
- UI remains responsive.
- User always understands what went wrong and what to do next.

### What Must Be Tested
- Run with no open document if possible.
- Run with no selection.
- Run with extremely long selected text.
- Cancel a long request.
- Retry after a failed request.
- Trigger timeout and verify add-in stays responsive.
- Confirm buttons disable and re-enable correctly.
- Verify no crash occurs after multiple failures.

---

## Milestone 10. Logging and Diagnostics

### Objective
Add useful local diagnostics without exposing sensitive content.

### Required Work
- Create `LoggingService`.
- Log:
  - timestamps
  - action name
  - scope
  - model
  - success or failure
  - duration
  - exception details
- Do not log full document text by default.
- Add optional debug mode for more verbose logs.
- Ensure logs help diagnose API and Word interop failures.

### Exit Criteria
- Failures can be investigated through logs.
- Logging does not expose secrets or full user text by default.

### What Must Be Tested
- Successful request creates a clean log entry.
- Failed request creates a clean log entry.
- API key never appears in logs.
- Full user text is not logged in default mode.
- Debug mode changes log verbosity correctly.
- Log file path and rotation behavior are documented.

---

## Milestone 11. UX Refinement and Session Stability

### Objective
Polish the workflow so the add-in feels stable and usable as a real tool.

### Required Work
- Improve status messages.
- Improve loading state visuals.
- Improve review pane layout.
- Keep the last result available during the session.
- Ensure switching documents does not corrupt pane state.
- Ensure pane actions always reflect the currently valid context.
- Improve user guidance text for privacy and first use.

### Exit Criteria
- The add-in feels coherent and professional.
- Session behavior remains stable over repeated use.

### What Must Be Tested
- Use the add-in repeatedly on multiple selections in one session.
- Switch between two Word documents and verify stability.
- Close and reopen the task pane after generating results.
- Confirm the last result remains available when expected.
- Confirm the pane does not show stale data in unsafe situations.
- Confirm first-use privacy notice appears appropriately.

---

## Milestone 12. Release Readiness

### Objective
Prepare the first complete usable version of the add-in.

### Required Work
- Finalize `README.md`.
- Finalize `SETUP.md`.
- Add known limitations.
- Add a manual test checklist.
- Add an architecture summary.
- Verify solution structure matches `AGENTS.md` requirements.
- Clean up code, comments, naming, and dead files.
- Confirm build instructions work from a clean environment.

### Exit Criteria
- Another developer can build and run the add-in using the documentation.
- Core acceptance criteria are satisfied.
- Known limitations are clearly documented.

### What Must Be Tested
- Fresh build from the documented setup steps.
- End-to-end flow from selection to AI result to apply action.
- All required buttons and settings are available.
- All required documentation is present.
- Acceptance criteria are reviewed one by one.

---

## Mandatory Stop-and-Verify Rule

The developer must not rush from one milestone to the next without verifying that the current milestone is stable.

At the end of each milestone, the developer must provide:
- a short summary of what was completed
- what files were added or modified
- what was tested
- what passed
- what failed or remains incomplete
- what the next milestone will implement

If a milestone is unstable, the developer must fix it before proceeding.

---

## Final Integration Validation

Before the project is considered complete, perform a final end-to-end validation covering the full workflow:

1. Open Word with the add-in loaded.
2. Open a local `.docx` file.
3. Select text.
4. Click `Improve Writing`.
5. Send the request to OpenRouter.
6. View the result in the review pane.
7. Apply the result using `Replace Selection`.
8. Repeat using `Insert Below`.
9. Test at least one additional prompt mode.
10. Confirm settings persistence.
11. Confirm safe behavior on one failure case such as invalid key or timeout.
12. Confirm logs are written without exposing secrets.

The final version is not complete until this end-to-end validation passes successfully.


# New Feature: Equation-Aware Insertion and Conversion

## Purpose

The add-in must support equation-aware insertion so that mathematical expressions are not pasted into Word as plain text.

The cleanest workflow for this add-in is:

**AI returns equation text -> add-in inserts it into a real Word equation box automatically.**

This feature is required because pasting LaTeX-style or equation-like text into a normal Word paragraph often causes the equation to appear flattened or broken instead of properly formatted.

## Feature Goals

The add-in should be able to:

- take currently selected text in the Word document and send it to the AI model through a dedicated equation-conversion prompt
- ask the model to return a single-line LaTeX equation only
- clean the model output before insertion by removing code fences, math wrappers, and extra whitespace
- insert the cleaned result into a real Microsoft Word equation object automatically
- support converting existing selected equation-like text into a Word equation object without calling the AI model
- keep equation handling separate from standard text replacement logic

## Required Ribbon Buttons

Add the following new ribbon buttons:

- `Insert AI Equation`
- `Convert Selected Text to Equation`

## Required Behavior

### Insert AI Equation
This command should:

1. take the currently selected text in the Word document
2. send that selected text to OpenRouter using a dedicated equation-conversion prompt
3. instruct the model to:
   - convert the selected content into a single-line LaTeX equation
   - return only the LaTeX equation
   - not include explanation, commentary, code fences, or extra text
4. clean the returned model output before insertion by:
   - removing code fences
   - removing surrounding `$...# Project Title

Local Microsoft Word VSTO Add-in for AI-Assisted Editing via OpenRouter

# Project Goal

Build a production-quality Microsoft Word COM/VSTO Add-in for Windows desktop Word that can read text from the active local Word document, send the text to OpenRouter for AI-assisted editing, and then present or apply the returned edits back into the document.

The add-in must be designed for local personal use first, with a clean architecture that can later be extended into a more advanced academic writing assistant.

## Primary Use Case

1. User opens a local `.docx` file in Microsoft Word.
2. User selects text or chooses to process the whole document or current paragraph.
3. User clicks a ribbon button such as `Improve Academic Writing`.
4. The add-in sends the relevant text plus instructions to OpenRouter.
5. The add-in shows the result in a review UI.
6. The user can insert, replace, append, or copy the AI result into the Word document.

# Important Context

- This project is not a Word web add-in.
- This project is specifically a VSTO / COM-style Word add-in using C# and .NET Framework / Visual Studio Tools for Office.

## Target Environment

- Windows 10 or Windows 11
- Microsoft Word Desktop
- Visual Studio with Office development tools
- User is the main operator on their own local machine

Microsoft documents that VSTO add-ins can automate Office, extend application features, and customize the Office UI, and Visual Studio provides Word VSTO add-in project templates for this purpose.

# Core Product Vision

The add-in should feel like a real desktop Word productivity tool, not a demo.

It should:

- integrate into the Word ribbon
- work on local documents currently opened in Word
- support academic and professional editing workflows
- use a safe and traceable edit pipeline
- be robust against Word crashes, API failures, and malformed responses
- avoid destructive edits by default
- be easy to configure for different OpenRouter models

# Non-Goals for Version 1

Do not build all advanced features immediately.

Version 1 should not include:

- automatic background scanning of entire folders
- file system crawling outside Word
- OCR
- citation verification against the internet
- track changes reverse engineering beyond practical Word object model use
- multi-user sync
- cloud file storage
- document indexing database
- user login system
- enterprise deployment portal

These may be considered later.

# High-Level Functional Requirements

## 1. Word Ribbon Integration

Create a custom ribbon tab or ribbon group with clear buttons.

### Minimum Buttons

- Improve Writing
- Academic Rewrite
- Shorten
- Expand
- Grammar Fix
- Custom Prompt
- Review Result
- Replace Selection
- Insert Below
- Settings

### Optional Extra Buttons

- Summarize Selection
- Convert to Bullet Points
- Convert to Formal Tone
- Reviewer Response Draft
- Thesis Style Rewrite

## 2. Input Scope Options

The add-in must support these input scopes:

- current selection
- current paragraph
- current page if feasible
- whole document, with guardrails
- user-selected text from a task pane textbox if needed

### Default Behavior

- if text is selected, operate on the selection
- if no text is selected, show a prompt asking whether to use current paragraph or whole document

## 3. Output Modes

Support these output modes:

- preview only
- replace current selection
- insert below selection
- insert in a new document
- copy result to clipboard

### Default Behavior

- preview first
- explicit user approval before replacing text

## 4. Prompt Modes

The add-in must support predefined task modes:

- grammar correction
- academic polishing
- concise rewrite
- expand with clarity
- formal tone
- reviewer response tone
- simplify language
- convert paragraph to structured bullets

Also support:

- custom free-text instruction entered by the user

## 5. OpenRouter Integration

The add-in must use OpenRouter, not OpenAI direct endpoints.

OpenRouter integration requirements:

- endpoint base must be configurable
- model name must be configurable
- API key must be configurable
- support OpenAI-compatible chat completion request shape
- support optional OpenRouter headers if configured
- parse normalized chat completion output
- handle provider/model failures gracefully

OpenRouter documents that its API is OpenAI-compatible and that chat completion requests can be sent in OpenAI-style format.

## 6. Safe Editing Behavior

The add-in must be conservative.

### Default Workflow

1. Read source text.
2. Send source text + instructions to model.
3. Show returned text in a review pane.
4. User chooses how to apply it.

Do not replace document text automatically without explicit user action.

## 7. Error Handling

The add-in must gracefully handle:

- no active document
- empty selection
- very large selection
- no internet connection
- invalid API key
- OpenRouter timeout
- malformed model response
- Word COM exceptions
- serialization errors
- settings missing
- document locked / protected

## 8. Logging

Implement local logging for diagnostics.

Log:

- timestamps
- action type
- selected scope
- model used
- token or estimated text length metadata if available
- request success/failure
- exception details
- truncated request/response metadata only

Do not log full sensitive document text by default.

Provide a debug mode to allow fuller logs if explicitly enabled.

# Required Architecture

## Solution Structure

Use a clean layered architecture with separation of concerns.

### Suggested Project Structure

```text
WordAiAddin
  ThisAddIn.cs
  Ribbon/
    AiRibbon.cs
    AiRibbon.Designer.cs
  TaskPane/
    ReviewPaneControl.cs
    SettingsControl.cs
  Services/
    WordDocumentService.cs
    SelectionService.cs
    PromptBuilderService.cs
    OpenRouterClient.cs
    ResponseParserService.cs
    EditApplicationService.cs
    SettingsService.cs
    LoggingService.cs
  Models/
    AiRequestOptions.cs
    AiPromptMode.cs
    AiResult.cs
    DocumentContext.cs
    AppSettings.cs
    OperationResult.cs
  Infrastructure/
    HttpClientFactory.cs
    SecureStorage.cs
  Utilities/
    TextCleaner.cs
    WordInteropHelpers.cs
    UiThreadHelpers.cs
```

## Core Design Principles

- keep Word interop isolated from networking logic
- keep prompt construction isolated from UI
- keep API client isolated from Word
- make task pane reusable across commands
- ensure each ribbon command is thin and delegates to services
- avoid duplicating Word COM access code
- centralize configuration and error handling

# Detailed Feature Specification

## A. Ribbon UI Specification

### Ribbon Group Name

Suggested group name:

`AI Writing Assistant`

### Ribbon Buttons

Each button should call a command handler that routes into a common pipeline.

#### Improve Writing

Purpose:
Improve clarity, grammar, structure, and readability while preserving meaning and approximate length.

#### Academic Rewrite

Purpose:
Rewrite in polished academic style suitable for thesis, journal, or formal research writing.

Special instructions:

- preserve technical meaning
- do not invent citations
- do not add references unless explicitly requested
- improve coherence and formal tone

#### Shorten

Purpose:
Condense the text while retaining key meaning.

#### Expand

Purpose:
Expand text with clearer explanation and smoother transitions without hallucinating facts.

#### Grammar Fix

Purpose:
Correct grammar, punctuation, spelling, and sentence flow.

#### Custom Prompt

Purpose:
Open dialog or task pane input to accept user instruction.

#### Review Result

Purpose:
Open or focus the review pane showing last generated result and source snippet.

#### Replace Selection

Purpose:
Apply the last approved AI output to the original selection.

#### Insert Below

Purpose:
Insert AI output below the selection or paragraph without replacing source text.

#### Settings

Purpose:
Open settings pane or dialog.

## B. Task Pane / Review Pane Specification

The task pane is central to usability.

### Review Pane Must Show

- action name
- model used
- source preview
- generated preview
- status message
- buttons for:
  - Replace Selection
  - Insert Below
  - Copy
  - Retry
  - Cancel
- optional diff view later

### Behavior

- after an AI call completes, focus the review pane
- display loading indicator while waiting
- display failures clearly
- keep the last result in memory for the session
- do not discard source context until user closes or new request replaces it

### Nice-to-have

- split view: original vs revised
- inline highlighting of changed sentences
- character count and word count

## C. Settings Specification

Create a local settings system.

### Required Settings

- OpenRouter API Key
- OpenRouter Base URL
- default model
- HTTP timeout seconds
- max input characters
- default mode
- optional app/site headers
- temperature
- top_p if used
- max tokens if supported by selected model
- debug logging on/off

### OpenRouter Defaults

Recommended defaults:

- Base URL: `https://openrouter.ai/api/v1`
- Chat completions path: `/chat/completions`
- optional headers:
  - `HTTP-Referer`
  - `X-Title`

OpenRouter documents these optional app-identification headers and OpenAI-compatible usage.

### Secret Handling

API key must not be hardcoded.

Preferred order:

1. Windows Credential Manager or DPAPI-protected local storage
2. encrypted user-scoped config
3. fallback plain local config only for development, with warnings

### Settings UX

- allow test connection button
- allow model name edit
- allow reset to defaults
- validate required fields before save

## D. OpenRouter API Specification

### Required Request Shape

Use OpenAI-compatible chat completion JSON.

Minimum request structure:

- model
- messages
- temperature if needed
- max_tokens if needed

Messages should usually include:

- system message with behavioral constraints
- user message with instructions + source text

### Required Headers

- `Authorization: Bearer <OPENROUTER_API_KEY>`
- `Content-Type: application/json`

Optional if configured:

- `HTTP-Referer`
- `X-Title`

### Response Parsing

Expect an OpenAI-compatible shape with:

- `choices`
- `choices[0].message.content`

OpenRouter documents normalized OpenAI-style response formatting for chat completions.

### Robustness Rules

- validate choices exists
- validate first choice exists
- validate message content is non-empty
- guard against nulls
- surface provider error bodies when available
- handle rate limits and transient failures
- support cancellation tokens
- support request timeout

### Model Flexibility

Do not hardcode a single provider model.

Allow user to enter any valid OpenRouter model string, for example:

- `openai/gpt-4.1`
- `anthropic/claude-*`
- `google/gemini-*`
- or any model string the user wants to try through OpenRouter

Do not assume one model's quirks.
Keep client generic.

## E. Prompt Engineering Specification

Prompting must be centralized in a `PromptBuilderService`.

### System Prompt Rules

The system prompt should instruct the model to:

- preserve meaning
- avoid hallucinating facts
- avoid inventing citations, references, equations, tables, or data
- keep names, numbers, and technical terms unchanged unless user explicitly requests otherwise
- return plain revised text only unless a structured mode explicitly asks for something else
- avoid commentary like "Here is the revised version"

### User Prompt Template

The user prompt should contain:

- task mode
- style instructions
- optional custom instruction
- source text clearly delimited

Example logical template:

```text
Task: Academic Rewrite

Constraints: preserve meaning, do not add citations, improve clarity, maintain paragraph structure unless needed

Text to revise: [content]
```

### Mode-Specific Prompting

Each button must map to a well-defined prompt profile.

#### Improve Writing

- improve flow, grammar, readability
- preserve tone and meaning
- minimal content expansion

#### Academic Rewrite

- formal scholarly tone
- better transitions
- preserve technical content
- do not fabricate literature context

#### Shorten

- reduce verbosity
- preserve key ideas
- no bullet points unless source already is bullets

#### Expand

- clarify and elaborate carefully
- do not invent facts
- keep original intent

#### Grammar Fix

- minimal rewrite
- fix grammar and punctuation only

#### Custom Prompt

- prepend safety constraints
- then pass user custom instruction

## F. Word Document Handling Specification

Create a dedicated `WordDocumentService`.

### Required Capabilities

- get active document
- get current selection text
- get current paragraph text
- replace selection text
- insert text below selection
- create new document with result
- safely collapse selection after insertion
- preserve reasonable formatting where possible

### Formatting Rules

Version 1 formatting strategy:

- preserve plain text content first
- basic paragraph fidelity preferred
- do not attempt full rich-text semantic preservation in first iteration
- if replacing selected rich text becomes unstable, start with text replacement and document known limitations

### Guardrails

- warn if selection is too long
- warn if whole document exceeds size threshold
- allow chunking later, but do not silently chunk in a way that breaks meaning without user awareness

### Protected Documents

If document is protected or read-only:

- preview still works
- application of edits should be blocked with clear message

## G. Apply Edits Strategy

There are multiple ways to apply edits. Implement in this order of priority.

### Version 1

- Replace selected text with revised text
- Insert revised text below selected text
- Copy revised text to clipboard
- Open revised text in new document

### Version 1.5

- Side-by-side original and revised sections
- Add revised text as Word comment
- Use Word Track Changes if feasible and stable

### Version 2

- Sentence-level diff application
- Paragraph-level structured edit operations
- selective accept/reject edits inside pane

## H. Threading and Responsiveness

Word add-ins must remain responsive.

### Requirements

- do not block the UI thread during HTTP requests
- use async networking where possible
- marshal Word COM interactions carefully onto the correct thread when needed
- disable action buttons during active request
- support cancel current request

### Show Visible Progress State

- Preparing text
- Sending request
- Waiting for model
- Rendering result
- Ready to apply

## I. Security and Privacy Requirements

This is very important.

### Data Handling

The add-in reads content from local Word documents and sends selected content to OpenRouter for model processing. This must be transparent in the UI.

### Privacy UX

Before first use:

- show notice that selected document text is transmitted to the configured AI provider through OpenRouter
- require user acknowledgment

### Secrets

- API key must never be hardcoded in source
- do not write API key to logs
- do not expose API key in UI after save except masked display

### Logging

Default logging policy:

- do not persist full document text
- store only diagnostics and small previews if debug enabled

### Secure Storage

Use best practical Windows local secret storage mechanism available for a desktop app.

## J. Error Messages and UX Language

Error messages should be human-readable.

Examples:

- "No active Word document found."
- "Please select some text first, or choose Current Paragraph."
- "OpenRouter API key is missing. Open Settings to configure it."
- "The request timed out. Please retry or reduce the selected text length."
- "The model returned an empty response."
- "This document is read-only, so the result can be previewed but not inserted."

Avoid raw stack traces in normal UI.
Detailed exceptions go to logs.

## K. Technical Stack Requirements

### Preferred Stack

- C#
- Visual Studio
- VSTO Word Add-in project template
- .NET Framework compatible with VSTO tooling in Visual Studio
- HttpClient for API communication
- JSON serialization with either:
  - `System.Text.Json` if project compatibility allows, or
  - `Newtonsoft.Json` if simpler for framework compatibility

### UI

- Ribbon designer for Word ribbon
- Custom task pane using WinForms user control first
- WPF only if there is a strong reason

### Why WinForms First

For a VSTO desktop add-in, WinForms task panes are straightforward and stable.

## L. Required Development Phases

### Phase 1: Foundation

Deliver:

- Word VSTO project created successfully
- custom ribbon appears in Word
- settings dialog/pane
- API key saved securely
- test connection to OpenRouter
- simple command: send selected text and show returned text in pane

### Phase 2: Editing Workflow

Deliver:

- predefined prompt modes
- review pane
- replace selection
- insert below
- copy result
- improved error handling
- session state for last result

### Phase 3: Quality and Stability

Deliver:

- robust logging
- timeout/cancellation
- read-only/protected document handling
- long text guardrails
- basic telemetry diagnostics local only
- polished UX

### Phase 4: Academic Enhancements

Deliver:

- thesis/journal writing presets
- reviewer response mode
- concise vs formal presets
- paragraph preservation improvements
- optional comments/track-changes style workflow

## M. Testing Requirements

### Manual Test Cases

Codex should produce a test checklist and make the application easy to test manually.

Minimum manual tests:

#### Word Integration

- Word opens with add-in loaded
- ribbon appears correctly
- task pane opens/closes
- add-in survives opening multiple documents

#### Selection Handling

- selected text can be read correctly
- empty selection shows friendly prompt
- multi-paragraph selection works
- very long selection triggers guardrail

#### API

- valid key succeeds
- invalid key shows clean error
- no internet shows clean error
- timeout shows clean error
- empty model response handled

#### Edit Application

- replace selection works
- insert below works
- copy works
- new document works

#### Settings

- settings save/reload correctly
- masked API key display
- test connection works
- invalid base URL blocked

#### Stability

- repeated use in one session
- switching between documents
- document closed during request
- task pane reopened after failure

### Suggested Automated Testing

Full Office UI automation is difficult, but non-interop services should still be testable.

Create unit-test-friendly logic for:

- prompt building
- response parsing
- settings validation
- request object creation
- text cleaning
- error mapping

## N. Coding Standards

Codex should follow these standards:

- use meaningful class names
- keep methods short
- avoid putting business logic in ribbon event handlers
- use dependency injection patterns where practical, even if lightweight
- comment non-obvious Word interop behavior
- centralize constants
- avoid magic strings
- dispose HTTP resources properly
- use cancellation tokens for API calls
- use `ConfigureAwait(false)` carefully in non-UI layers
- guard Word COM object access carefully
- do not swallow exceptions silently

## O. Required Deliverables from Codex

Codex should produce:

- Complete VSTO Word add-in solution
- Readable source code with folder organization
- `README.md` with:
  - prerequisites
  - how to run
  - how to configure OpenRouter
  - how to test
- `SETUP.md` with:
  - Visual Studio prerequisites
  - Office prerequisites
  - trust center notes if relevant
  - build and debug steps
- `AGENTS.md` compliance notes explaining how architecture maps to this spec
- sample settings template, but without real secrets
- basic screenshots if possible
- known limitations list

## P. Explicit Implementation Constraints

Codex must respect these:

- use OpenRouter, not OpenAI direct API
- do not hardcode secrets
- do not auto-edit without user confirmation by default
- do not implement unsafe filesystem scanning
- do not require cloud storage integration
- do not assume Office web add-in model
- do not replace the whole document silently
- do not fabricate citations or references in prompts
- do not build a prototype that only works in a console app
- do not place all logic inside `ThisAddIn.cs`

## Q. Suggested Initial Command Flow

The first end-to-end command to implement should be:

`Improve Writing` flow

1. User selects text in Word.
2. User clicks `Improve Writing`.
3. Add-in reads selected text.
4. Add-in builds prompt.
5. Add-in sends chat completion request to OpenRouter.
6. Add-in parses returned revised text.
7. Add-in opens review pane showing original and revised text.
8. User clicks `Replace Selection` or `Insert Below`.

This should be the first working milestone.

## R. Suggested OpenRouter Client Behavior

The `OpenRouterClient` should:

- accept settings object
- build OpenAI-compatible request JSON
- send request to configured base URL + path
- add bearer auth header
- optionally add `HTTP-Referer` and `X-Title`
- deserialize response
- return a normalized internal `AiResult`
- return useful structured errors

### Internal Normalized Result Example Fields

- `Success`
- `OutputText`
- `RawResponseSnippet`
- `ErrorCode`
- `ErrorMessage`
- `ModelUsed`
- `ProviderUsed` if available

## S. Long Text Strategy

Version 1 should not try to be too smart.

### Rules

- if text exceeds configured safe limit, show a warning
- offer:
  - cancel
  - continue anyway
  - summarize instead
- document chunking may be added later, but must preserve ordering and not silently merge disconnected sections

## T. Academic Writing Presets for Future Expansion

Because this tool is meant to help with research writing, design it so these can be added later easily:

- Thesis Style
- Journal Style
- Reviewer Response
- Cover Letter
- Abstract Refinement
- Discussion Polishing
- Methodology Formalization
- Simpler English for clarity
- Stronger academic tone
- No em dash style preference

The prompt builder should make adding these trivial.

## U. Suggested User Experience Copy

Examples of labels:

- "Revise selected text with AI"
- "Preview before applying changes"
- "Your selected text will be sent to the configured OpenRouter model"
- "No text selected. Choose Current Paragraph or cancel."

Make UX calm and professional, suitable for academic use.

## V. Known Challenges to Anticipate

Codex should design around these challenges:

- Word COM interop can be fragile if accessed carelessly
- VSTO generally aligns with .NET Framework-era Office tooling
- async + UI + COM requires care
- preserving rich Word formatting perfectly is hard
- large document edits can feel slow
- some models may return extra commentary unless prompts are strict
- API/network failures must not damage document state

Microsoft's VSTO documentation emphasizes Word/Office object model access and the generated add-in class lifecycle, while Office Add-ins are a separate web technology stack, so the implementation should remain squarely within the VSTO model here.

## W. Acceptance Criteria

The project is considered successful when all of the following are true:

- The add-in loads in desktop Word on Windows.
- A custom ribbon is visible.
- User can configure OpenRouter API key and model.
- User can select text and send it to OpenRouter.
- The result is shown in a review pane.
- User can replace the selection with the revised text.
- User can insert the revised text below instead.
- Errors are handled cleanly.
- No secrets are hardcoded.
- Code is organized into services and not tightly coupled.

## X. Final Instruction to Codex

Build this as if it will become a serious academic desktop writing assistant for Microsoft Word.

Prioritize:

- correctness
- safety
- maintainability
- clean architecture
- a working end-to-end editing loop
- good UX for local document editing

Do not optimize for quick hacks.
Do not collapse the architecture into one file.
Deliver a clean first version that can be extended confidently.


# Milestones and Validation Plan

The project must be developed in controlled milestones.  
At the end of each milestone, the developer must stop, verify the required functionality, and confirm that the milestone is stable before moving to the next one.

The goal is to avoid building too many layers on top of an unstable Word/VSTO foundation.

## Milestone 0. Environment and Project Bootstrap

### Objective
Set up the development environment and create a working Word VSTO add-in project that loads correctly in Microsoft Word.

### Required Work
- Create the Visual Studio solution for a Microsoft Word VSTO Add-in.
- Confirm the add-in loads into desktop Word without errors.
- Confirm the generated `ThisAddIn` lifecycle works properly.
- Set up the initial folder structure:
  - `Ribbon/`
  - `TaskPane/`
  - `Services/`
  - `Models/`
  - `Infrastructure/`
  - `Utilities/`
- Add a basic `README.md` and `SETUP.md`.
- Add placeholder logging initialization.
- Ensure project references and NuGet packages are clean and minimal.

### Exit Criteria
- The add-in launches with Word.
- No load-time exception occurs.
- The solution builds successfully in Visual Studio.
- The project structure matches the architecture plan.

### What Must Be Tested
- Build the solution successfully.
- Start debugging and confirm Word opens with the add-in loaded.
- Close and reopen Word to ensure the add-in still loads.
- Verify no trust-center or manifest-related error appears.
- Verify the project can be rebuilt cleanly after closing Word.

---

## Milestone 1. Ribbon Foundation

### Objective
Create the ribbon UI and confirm Word command integration works reliably.

### Required Work
- Create a custom ribbon group or tab named `AI Writing Assistant`.
- Add these buttons at minimum:
  - `Improve Writing`
  - `Review Result`
  - `Settings`
- Connect each button to a lightweight handler.
- For now, handlers may show placeholder dialogs or status messages.
- Keep ribbon code thin and avoid business logic inside the ribbon class.

### Exit Criteria
- The ribbon appears correctly in Word.
- Each button can be clicked without crashing Word.
- Button click events are routed correctly.

### What Must Be Tested
- Ribbon is visible in a new blank document.
- Ribbon is visible in an existing `.docx` document.
- Each button click executes the expected placeholder action.
- Reopen Word and verify ribbon still appears.
- Switch between multiple documents and verify ribbon remains stable.

---

## Milestone 2. Task Pane Foundation

### Objective
Create a custom task pane that will later host the review and settings UI.

### Required Work
- Create a WinForms-based custom task pane.
- Make the pane open from the ribbon.
- Add placeholder UI fields for:
  - source text
  - generated text
  - status
  - `Replace Selection`
  - `Insert Below`
  - `Copy`
- Add methods to show, hide, and focus the pane.
- Keep pane creation centralized and reusable.

### Exit Criteria
- The task pane opens and closes reliably.
- The pane can be shown repeatedly without duplicate pane issues.
- The add-in can focus the pane programmatically.

### What Must Be Tested
- Open pane from ribbon.
- Close and reopen pane multiple times.
- Verify no duplicate panes are created unintentionally.
- Open multiple Word documents and verify pane behavior remains stable.
- Confirm placeholder controls render properly.

---

## Milestone 3. Word Document Access Layer

### Objective
Implement safe document and selection access through a dedicated service layer.

### Required Work
- Create `WordDocumentService`.
- Implement:
  - get active document
  - get selected text
  - get current paragraph text
  - replace selected text
  - insert text below selection
  - create new document with text
- Add guardrails for:
  - no active document
  - empty selection
  - protected/read-only document
- Keep Word interop inside service classes.

### Exit Criteria
- The add-in can read selection text correctly.
- The add-in can replace selected text safely.
- The add-in can insert generated text below the selection.
- Failures are handled with clear UI messages.

### What Must Be Tested
- Select one sentence and retrieve it correctly.
- Select multiple paragraphs and retrieve them correctly.
- Try with no selection and verify friendly message.
- Replace selected text and confirm correct replacement.
- Insert below selected text and confirm placement.
- Open a read-only or protected document and verify preview works but edit actions are blocked.
- Open a blank document and verify no crash occurs.

---

## Milestone 4. Settings and Secure Configuration

### Objective
Implement local configuration and secure storage for OpenRouter connectivity.

### Required Work
- Create `AppSettings` model and `SettingsService`.
- Add settings UI for:
  - OpenRouter API key
  - base URL
  - model
  - timeout
  - max input size
  - optional headers
  - debug logging toggle
- Mask the API key in UI.
- Store secrets securely using preferred local secure storage.
- Add validation for required settings.
- Add reset-to-defaults support.

### Exit Criteria
- Settings can be saved and reloaded across sessions.
- API key is not hardcoded.
- Invalid configuration is blocked with clear guidance.

### What Must Be Tested
- Save settings and restart Word, then verify they persist.
- Verify masked API key display.
- Enter invalid base URL and confirm validation error.
- Leave required fields empty and confirm save is blocked.
- Reset settings and confirm defaults are restored.
- Confirm API key is not printed in logs.

---

## Milestone 5. OpenRouter Connectivity

### Objective
Implement a working OpenRouter client with robust request and response handling.

### Required Work
- Create `OpenRouterClient`.
- Build OpenAI-compatible chat completion request objects.
- Send requests to configured OpenRouter endpoint.
- Add required headers:
  - `Authorization`
  - `Content-Type`
- Add optional headers if configured:
  - `HTTP-Referer`
  - `X-Title`
- Parse response safely from:
  - `choices[0].message.content`
- Implement timeout, cancellation, and structured error handling.
- Add a `Test Connection` action.

### Exit Criteria
- The add-in can successfully call OpenRouter with a test prompt.
- Common API failures are surfaced cleanly.
- Empty or malformed responses do not crash the add-in.

### What Must Be Tested
- Test connection with valid API key.
- Test connection with invalid API key.
- Test connection with no internet.
- Test connection with wrong base URL.
- Simulate timeout and verify clear error.
- Verify structured parsing of normal responses.
- Verify malformed or empty response is handled gracefully.

---

## Milestone 6. Prompt Builder and First AI Flow

### Objective
Implement the first true AI-assisted editing workflow using selected text.

### Required Work
- Create `PromptBuilderService`.
- Implement prompt template for `Improve Writing`.
- Add system prompt and user prompt structure.
- Read selected text from Word.
- Send selected text to OpenRouter.
- Receive the revised text.
- Show the result in the review pane.
- Do not auto-apply the result.

### Exit Criteria
- The user can select text, click `Improve Writing`, and see revised text in the review pane.
- The response is clean text, not chatty assistant commentary.
- Prompt construction is centralized and reusable.

### What Must Be Tested
- Select short text and run `Improve Writing`.
- Select a long paragraph and run `Improve Writing`.
- Verify original text is shown in preview.
- Verify revised text is shown in preview.
- Verify the model does not return unwanted commentary in most cases.
- Verify empty response path still works safely.
- Verify task pane updates correctly after response completes.

---

## Milestone 7. Apply Result Actions

### Objective
Allow the user to safely apply AI-generated output back into Word.

### Required Work
- Connect review pane buttons to application logic.
- Implement:
  - `Replace Selection`
  - `Insert Below`
  - `Copy to Clipboard`
  - `Open in New Document`
- Preserve the correct source-target relationship for the last generated result.
- Prevent applying a result if the original context is invalid or missing.

### Exit Criteria
- The user can preview and then apply the output in multiple ways.
- No destructive edit occurs without explicit user action.
- Clipboard and new-document flow work reliably.

### What Must Be Tested
- Generate a result, then replace selection.
- Generate a result, then insert below.
- Generate a result, then copy to clipboard.
- Generate a result, then open in new document.
- Try applying without a valid last result and verify friendly error.
- Change document after generation and verify behavior remains safe.
- Confirm no unintended silent replacement happens.

---

## Milestone 8. Multiple Prompt Modes

### Objective
Expand beyond the first mode into a reusable prompt-mode system.

### Required Work
- Add support for:
  - `Academic Rewrite`
  - `Shorten`
  - `Expand`
  - `Grammar Fix`
  - `Custom Prompt`
- Represent modes through a model or enum such as `AiPromptMode`.
- Route all command buttons through a common command pipeline.
- Support user-entered custom instruction safely.

### Exit Criteria
- All core prompt modes work through one reusable architecture.
- New prompt modes can be added without rewriting the whole flow.

### What Must Be Tested
- Each mode runs successfully on the same selected text.
- `Grammar Fix` produces minimal rewrite.
- `Shorten` reduces verbosity.
- `Expand` adds clarity without obvious hallucination.
- `Academic Rewrite` raises formality.
- `Custom Prompt` accepts free-text instruction and returns result.
- Switching between modes in one session remains stable.

---

## Milestone 9. Guardrails, Errors, and Resilience

### Objective
Make the add-in safe and reliable under normal failure conditions.

### Required Work
- Add long-text guardrails.
- Add warnings for oversized selections.
- Add retry support.
- Add request cancellation support.
- Improve messaging for:
  - no document
  - no selection
  - protected document
  - timeout
  - invalid response
  - missing settings
- Ensure buttons are disabled during in-flight requests where appropriate.

### Exit Criteria
- The add-in behaves predictably under errors.
- UI remains responsive.
- User always understands what went wrong and what to do next.

### What Must Be Tested
- Run with no open document if possible.
- Run with no selection.
- Run with extremely long selected text.
- Cancel a long request.
- Retry after a failed request.
- Trigger timeout and verify add-in stays responsive.
- Confirm buttons disable and re-enable correctly.
- Verify no crash occurs after multiple failures.

---

## Milestone 10. Logging and Diagnostics

### Objective
Add useful local diagnostics without exposing sensitive content.

### Required Work
- Create `LoggingService`.
- Log:
  - timestamps
  - action name
  - scope
  - model
  - success or failure
  - duration
  - exception details
- Do not log full document text by default.
- Add optional debug mode for more verbose logs.
- Ensure logs help diagnose API and Word interop failures.

### Exit Criteria
- Failures can be investigated through logs.
- Logging does not expose secrets or full user text by default.

### What Must Be Tested
- Successful request creates a clean log entry.
- Failed request creates a clean log entry.
- API key never appears in logs.
- Full user text is not logged in default mode.
- Debug mode changes log verbosity correctly.
- Log file path and rotation behavior are documented.

---

## Milestone 11. UX Refinement and Session Stability

### Objective
Polish the workflow so the add-in feels stable and usable as a real tool.

### Required Work
- Improve status messages.
- Improve loading state visuals.
- Improve review pane layout.
- Keep the last result available during the session.
- Ensure switching documents does not corrupt pane state.
- Ensure pane actions always reflect the currently valid context.
- Improve user guidance text for privacy and first use.

### Exit Criteria
- The add-in feels coherent and professional.
- Session behavior remains stable over repeated use.

### What Must Be Tested
- Use the add-in repeatedly on multiple selections in one session.
- Switch between two Word documents and verify stability.
- Close and reopen the task pane after generating results.
- Confirm the last result remains available when expected.
- Confirm the pane does not show stale data in unsafe situations.
- Confirm first-use privacy notice appears appropriately.

---

## Milestone 12. Release Readiness

### Objective
Prepare the first complete usable version of the add-in.

### Required Work
- Finalize `README.md`.
- Finalize `SETUP.md`.
- Add known limitations.
- Add a manual test checklist.
- Add an architecture summary.
- Verify solution structure matches `AGENTS.md` requirements.
- Clean up code, comments, naming, and dead files.
- Confirm build instructions work from a clean environment.

### Exit Criteria
- Another developer can build and run the add-in using the documentation.
- Core acceptance criteria are satisfied.
- Known limitations are clearly documented.

### What Must Be Tested
- Fresh build from the documented setup steps.
- End-to-end flow from selection to AI result to apply action.
- All required buttons and settings are available.
- All required documentation is present.
- Acceptance criteria are reviewed one by one.

---

## Mandatory Stop-and-Verify Rule

The developer must not rush from one milestone to the next without verifying that the current milestone is stable.

At the end of each milestone, the developer must provide:
- a short summary of what was completed
- what files were added or modified
- what was tested
- what passed
- what failed or remains incomplete
- what the next milestone will implement

If a milestone is unstable, the developer must fix it before proceeding.

---

## Final Integration Validation

Before the project is considered complete, perform a final end-to-end validation covering the full workflow:

1. Open Word with the add-in loaded.
2. Open a local `.docx` file.
3. Select text.
4. Click `Improve Writing`.
5. Send the request to OpenRouter.
6. View the result in the review pane.
7. Apply the result using `Replace Selection`.
8. Repeat using `Insert Below`.
9. Test at least one additional prompt mode.
10. Confirm settings persistence.
11. Confirm safe behavior on one failure case such as invalid key or timeout.
12. Confirm logs are written without exposing secrets.

The final version is not complete until this end-to-end validation passes successfully.


# New Feature: Equation-Aware Insertion and Conversion

## Purpose

The add-in must support equation-aware insertion so that mathematical expressions are not pasted into Word as plain text.

The cleanest workflow for this add-in is:

**AI returns equation text -> add-in inserts it into a real Word equation box automatically.**

This feature is required because pasting LaTeX-style or equation-like text into a normal Word paragraph often causes the equation to appear flattened or broken instead of properly formatted.

, `$...$`, `\(...\)`, `\[...\]`, or similar wrappers
   - trimming whitespace and forcing a single-line result
5. automatically replace the selected text with a real Word equation object built from the cleaned LaTeX
6. show a clear error such as `Please select the text you want to convert into an equation.` if nothing is selected
7. never depend on the last generated result in the review pane
8. never ask the user whether to insert as text or equation for this command

### Convert Selected Text to Equation
This command should:

1. read the currently selected text in the Word document
2. determine whether it appears to be equation-like content
3. replace or transform that selected plain text into a real Word equation object
4. render it as a professional formatted equation in Word
5. fail safely with a clear message if the selected text does not appear to be equation content

## Detection Rules

The add-in should include lightweight equation detection heuristics for `Convert Selected Text to Equation`.

Possible indicators include:
- LaTeX-style commands such as `\frac`, `\sum`, `\int`, `\alpha`, `\beta`, `\sqrt`
- repeated use of `^`, `_`, `{}`, `\`, or math delimiters
- expressions containing integral, summation, fraction, or matrix-like patterns
- symbol-heavy formula text

Automatic detection should be conservative.

`Insert AI Equation` does not use the old text-versus-equation popup. It is a direct equation workflow:

**selected text -> dedicated AI equation request -> cleaned one-line LaTeX preview in review pane -> user applies as real Word equation**

## Recommended Architecture

Implement equation handling in a dedicated service, for example:

- `Services/EquationService.cs`

This service should be responsible for:
- equation detection
- equation insertion
- selected-text conversion
- any Word-equation-specific interop logic

Do not mix equation-specific Word object model logic into the standard text editing pipeline unless necessary.

## Separation of Responsibilities

### Standard Text Flow
Use the normal text editing pipeline for:
- paragraphs
- rewritten text
- summaries
- formal writing improvements
- standard prose output

### Equation Flow
Use the equation pipeline for:
- mathematical expressions
- LaTeX-style expressions
- symbol-heavy formulas
- integrals, summations, fractions, matrices, subscripts, and superscripts

## UX Requirements

The UI should make the equation workflow clear.

Suggested labels:
- `Insert AI Equation`
- `Convert Selected Text to Equation`
- `Please select the text you want to convert into an equation.`
- `The selected text does not appear to be equation content.`
- `Failed to create Word equation object.`
- `Equation conversion could not be completed.`

Do not show the old popup that asks whether to insert as normal text or as an equation.

## Safety Requirements

- Do not silently replace normal prose with an equation object unless the user explicitly invoked an equation command.
- `Insert AI Equation` should be a direct action only for the current selected text.
- If the AI request fails, show a clean error message and do not modify the document.
- If equation insertion fails after a successful AI response, preserve the returned LaTeX in the review pane or another copy-friendly fallback so the user can copy it manually.
- Do not let equation insertion errors crash Word or corrupt the document.
- Normal text editing commands such as `Improve Writing`, `Replace Selection`, and `Insert Below` must continue to use the normal prose workflow by default.

## Technical Notes

The add-in should rely on Microsoft Word's native equation system rather than trying to fake formatting using plain text.

The intended workflow is:

**AI returns equation text -> add-in inserts it into a real Word equation box automatically.**

This should be the preferred behavior for AI-generated equations and for user-selected equation-like content that needs proper formatting in Word.

## Testing Requirements for Equation Feature

The implementation must be tested with examples covering:

- fractions
- square roots
- integrals with upper and lower limits
- summations with upper and lower limits
- Greek letters
- superscripts and subscripts
- multi-term expressions
- equation-like selected text already present in the document

The following must be verified:

- equations are inserted as real Word equations, not plain text
- selected text can be converted into a Word equation object
- the add-in does not crash if Word equation insertion fails
- fallback behavior works correctly
- normal text editing still works unchanged

## Milestone 13. Equation-Aware Insertion and Conversion

### Objective
Add a dedicated equation workflow so selected content can be converted by the AI into LaTeX and inserted into Microsoft Word as a real equation object, while also supporting direct conversion of selected equation-like plain text.

### Required Work
- Add two new ribbon buttons:
  - `Insert AI Equation`
  - `Convert Selected Text to Equation`
- Create a dedicated service such as `EquationService`.
- Implement a dedicated AI prompt for `Insert AI Equation` that:
  - uses the current document selection
  - asks the model for a single-line LaTeX equation only
  - rejects commentary, code fences, and extra text
- Clean the model output before insertion by removing wrappers and forcing a single-line LaTeX result.
- Show the suggested equation in the review pane for `Insert AI Equation` before changing the document.
- Support conversion of selected equation-like plain-text content into a real Word equation object for `Convert Selected Text to Equation`.
- Keep equation handling separate from the normal text insertion and replacement workflow.
- Add safe fallback behavior if AI conversion or equation rendering fails.
- Remove the old popup that asked whether to insert equation-like content as normal text or as an equation.

### Exit Criteria
- `Insert AI Equation` sends the current selection through a dedicated equation prompt.
- The returned equation is cleaned and inserted automatically as a real Word equation object.
- `Insert AI Equation` does not depend on the review pane's last generated result.
- `Insert AI Equation` does not show the old text-versus-equation popup.
- `Convert Selected Text to Equation` converts selected equation-like plain text into a Word equation object.
- The equation workflow does not break the normal text editing workflow.
- Failures are handled safely with clear user feedback.

### What Must Be Tested
- Run `Insert AI Equation` on selected prose that describes an equation and verify the add-in sends a dedicated equation-conversion request.
- Verify the model output is cleaned by removing code fences and math wrappers before insertion.
- Verify `Insert AI Equation` shows the suggested equation in the review pane and then inserts a real Word equation object only after the user applies it.
- Verify `Insert AI Equation` shows `Please select the text you want to convert into an equation.` when no text is selected.
- Verify `Convert Selected Text to Equation` converts selected plain-text equation content into a Word equation object.
- Verify fallback behavior if equation insertion fails after the AI returns LaTeX.
- Verify normal non-equation text still uses the normal editing pipeline.
- Verify Word does not crash during equation insertion or conversion.

### Notes
The preferred equation workflow is:

**selected text -> dedicated AI equation request -> cleaned one-line LaTeX preview -> user-approved Word equation insertion**

This milestone is complete only when `Insert AI Equation` is a preview-first AI-powered equation command and mathematical content requested through that command is reviewed first, then inserted as a real Word equation instead of plain paragraph text.

