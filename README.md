# Solution Architecture Agent

This repository contains the **Solution Architecture Agent**, a workflow and set of scripts designed to ingest product strategy/requirement documents and generate 8 comprehensive architectural specification documents as Microsoft Word (`.docx`) files.

---

## Directory Structure

*   `inputs/`: Place your input product strategy or requirement Word documents (`.docx`) here.
*   `outputs/`: The generated architecture documents will be saved here.
*   `.agents/plugins/arch-agent/skills/arch-agent/scripts/`: Python scripts for docx/markdown conversions.
*   `.agents/plugins/arch-agent/skills/arch-agent/templates/`: Markdown templates for the intake form and architecture pages.
*   `.agents/plugins/arch-agent/skills/arch-agent/memory/`: Directory for keeping the current session's state.


---

## User Flow

```mermaid
graph TD
    A["Start: Target Strategy docx"] --> B["1. Ingest: Convert Strategy to Markdown"]
    B --> C["2. Pre-fill: Create Intake Form (Markdown to docx)"]
    C --> D["3. Complete: User fills in missing form sections (Human-in-the-Loop)"]
    D --> E["4. Ingest Form: Convert completed docx back to Markdown"]
    E --> F["5. Merge: Build session_context.md"]
    F --> G["6. Review & Approve: Sequential draft approval (Human-in-the-Loop)"]
    G --> H["7. Compile: Convert draft Markdown files to docx in outputs/"]
    H --> I["Finish: Generated Architecture docx files"]

    style D fill:#FFF2CC,stroke:#D6B656,stroke-width:3px
    style G fill:#FFF2CC,stroke:#D6B656,stroke-width:3px
```

---

## Prerequisites

1.  **Python 3.10+**
2.  **uv** (Recommended Python package runner). You can install it via:
    *   **Windows (PowerShell)**:
        ```powershell
        powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
        ```
    *   **macOS/Linux**:
        ```bash
        curl -LsSf https://astral.sh/uv/install.sh | sh
        ```
3.  Alternatively, you can install the dependencies manually using pip:
    ```bash
    pip install python-docx
    ```

---

## How to Run the Agent

### Step 1 — Ingest Input Documents

1.  Place your strategy or requirement document (e.g. `Product_Strategy.docx`) in the `inputs/` directory.
2.  Convert it to markdown by running:
    *   **Windows (PowerShell)**:
        ```powershell
        $env:PYTHONUTF8 = 1
        uv run .agents/plugins/arch-agent/skills/arch-agent/scripts/docx_to_md.py "inputs/Product_Strategy.docx" | Out-File -Encoding utf8 ".agents/plugins/arch-agent/skills/arch-agent/memory/temp_strategy.md"
        ```
    *   **macOS/Linux / Git Bash**:
        ```bash
        export PYTHONUTF8=1
        uv run .agents/plugins/arch-agent/skills/arch-agent/scripts/docx_to_md.py "inputs/Product_Strategy.docx" > ".agents/plugins/arch-agent/skills/arch-agent/memory/temp_strategy.md"
        ```

### Step 2 — Create and Complete the Intake Form

1.  The agent pre-fills the intake template using findings from Step 1 and compiles it to Word:
    *   **Windows (PowerShell)**:
        ```powershell
        $env:PYTHONUTF8 = 1
        uv run .agents/plugins/arch-agent/skills/arch-agent/scripts/md_to_docx.py ".agents/plugins/arch-agent/skills/arch-agent/memory/temp_intake_form.md" "Architecture_Intake_Form.docx"
        ```
    *   **macOS/Linux**:
        ```bash
        export PYTHONUTF8=1
        uv run .agents/plugins/arch-agent/skills/arch-agent/scripts/md_to_docx.py ".agents/plugins/arch-agent/skills/arch-agent/memory/temp_intake_form.md" "Architecture_Intake_Form.docx"
        ```
2.  Open **`Architecture_Intake_Form.docx`**, fill in all sections marked `[Please complete]`, save it, and close the file.

### Step 3 — Parse the Completed Intake Form

1.  Convert the completed form back into markdown:
    *   **Windows (PowerShell)**:
        ```powershell
        $env:PYTHONUTF8 = 1
        uv run .agents/plugins/arch-agent/skills/arch-agent/scripts/docx_to_md.py "Architecture_Intake_Form.docx" | Out-File -Encoding utf8 ".agents/plugins/arch-agent/skills/arch-agent/memory/temp_completed_intake.md"
        ```
    *   **macOS/Linux**:
        ```bash
        export PYTHONUTF8=1
        uv run .agents/plugins/arch-agent/skills/arch-agent/scripts/docx_to_md.py "Architecture_Intake_Form.docx" > ".agents/plugins/arch-agent/skills/arch-agent/memory/temp_completed_intake.md"
        ```
2.  The agent merges the completed answers with the strategy data into `.agents/plugins/arch-agent/skills/arch-agent/memory/session_context.md`.

### Step 4 — Generate Architecture Documents

For each of the following 8 architecture chapters:
1.  Solution Architecture
2.  Infrastructure Architecture
3.  Data Architecture
4.  Integration Architecture
5.  Deployment Architecture
6.  Technology Stack
7.  Security Architecture
8.  Non-Functional Requirements

The agent compiles the draft markdown page to Word:
*   **Compile Draft to Word**:
    ```bash
    uv run .agents/plugins/arch-agent/skills/arch-agent/scripts/md_to_docx.py ".agents/plugins/arch-agent/skills/arch-agent/memory/temp_draft.md" "outputs/Page_Name.docx"
    ```

---

## Resetting the Session

To clear all session data and start over, delete the temporary files inside the `memory/` folder:
*   **Windows (PowerShell)**:
    ```powershell
    Remove-Item -Path ".agents/plugins/arch-agent/skills/arch-agent/memory/*" -Force
    ```
*   **macOS/Linux**:
    ```bash
    rm -rf .agents/plugins/arch-agent/skills/arch-agent/memory/*
    ```
