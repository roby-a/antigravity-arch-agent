---
name: arch-agent
description: >-
  Generates comprehensive Solution Architecture documentation as Microsoft Word (.docx) files
  from local requirements and strategy Word documents. It guides the user through an intake
  form and page-by-page review.
---

# Solution Architecture Word Agent

This skill guides you through the ingestion of product strategy/requirements Word documents, creation and parsing of a local intake form, and generation of 8 detailed architecture Word documents using `python-docx` and Mermaid diagram rendering.

## Directory Structure

Ensure the following directory structure is used in `D:\Projects\Antigravity Solution Architecture Agent\`:
*   `inputs/`: Place your input product strategy or requirement Word documents (`.docx`) here.
*   `outputs/`: The generated architecture documents will be saved here.
*   `.agents/plugins/arch-agent/skills/arch-agent/scripts/`: Contains Python scripts for conversions.
*   `.agents/plugins/arch-agent/skills/arch-agent/templates/`: Contains markdown templates.
*   `.agents/plugins/arch-agent/skills/arch-agent/memory/`: Contains the session state.

---

## Steps

### Step 1 — Ingest Input Documents
1. Verify that the user has placed one or more `.docx` files in `inputs/`. If empty, prompt the user to add files.
2. For each `.docx` file in `inputs/`, convert it to markdown by running:
   ```powershell
   uv run .agents/plugins/arch-agent/skills/arch-agent/scripts/docx_to_md.py "inputs/filename.docx" > "memory/temp_strategy.md"
   ```
3. Merge and analyze the strategy content to extract:
   * Product name and domain
   * Personas, actors, and user roles
   * MVP scope and core features
   * Integrations and compliance needs

---

### Step 2 — Create Intake Form
1. Read the intake form template at `templates/intake_form.md`.
2. Pre-fill the template using findings from Step 1.
3. Save the pre-filled form as markdown: `memory/temp_intake_form.md`.
4. Compile it into a `.docx` file for the user:
   ```powershell
   uv run .agents/plugins/arch-agent/skills/arch-agent/scripts/md_to_docx.py "memory/temp_intake_form.md" "Architecture_Intake_Form.docx"
   ```
5. Tell the user:
   > "The intake form has been generated at **[Architecture_Intake_Form.docx](file:///D:/Projects/Antigravity%20Solution%20Architecture%20Agent/Architecture_Intake_Form.docx)**. Please open it, complete any missing sections marked `[Please complete]`, save it, and then reply with `done` or `ready`."
6. **Stop and wait for the user to confirm.**

---

### Step 3 — Parse Intake Form & Write Session Context
1. When the user confirms, read the updated `Architecture_Intake_Form.docx`:
   ```powershell
   uv run .agents/plugins/arch-agent/skills/arch-agent/scripts/docx_to_md.py "Architecture_Intake_Form.docx" > "memory/temp_completed_intake.md"
   ```
2. Parse the answers from the completed form and combine them with the strategy markdown.
3. Write the unified session context to `.agents/plugins/arch-agent/skills/arch-agent/memory/session_context.md`.

---

### Step 4 — Generate Architecture Pages (Sequential Review)
For each of the following 8 documents:
1. Solution Architecture
2. Infrastructure Architecture
3. Data Architecture
4. Integration Architecture
5. Deployment Architecture
6. Technology Stack
7. Security Architecture
8. Non-Functional Requirements

Follow this procedure:
1. Read the template in `templates/` (e.g. `templates/solution_architecture.md`).
2. Generate the page in Markdown using the `session_context.md` values. Do not use placeholders; write real content. Ensure all Mermaid code blocks are properly formatted.
3. Show the generated markdown preview in the chat.
4. Ask the user:
   > "Here is the draft for **[Page Name]**. Reply with:
   > * `publish` to write it to Word
   > * `revise: [your feedback]` to request changes
   > * `skip` to skip this document"
5. If `publish` is selected:
   * Save the markdown draft as `memory/temp_draft.md`.
   * Compile it to `.docx`:
     ```powershell
     uv run .agents/plugins/arch-agent/skills/arch-agent/scripts/md_to_docx.py "memory/temp_draft.md" "outputs/Page_Name.docx"
     ```
   * Update the status index in `memory/session_context.md` and move to the next page.
6. If `revise: ...` is selected, rewrite the markdown using the feedback and show the preview again.
7. If `skip` is selected, mark it as skipped and proceed to the next page.

---

### Step 5 — Final Report
Once all documents are completed, present a summary table of the generated files in `outputs/` with links.
