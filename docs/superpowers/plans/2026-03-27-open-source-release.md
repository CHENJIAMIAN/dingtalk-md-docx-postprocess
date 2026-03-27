# Open Source Release Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Prepare this repository for a public open-source release under the name `dingtalk-md-docx-postprocess`.

**Architecture:** Keep the existing single-script structure, add release metadata and contributor-facing documentation, and exclude generated artifacts from version control. Preserve the current sample fixture unless the owner later decides to replace it.

**Tech Stack:** PowerShell, Git, Markdown

---

### Task 1: Add Release Metadata

**Files:**
- Create: `README.md`
- Create: `LICENSE`
- Create: `.gitignore`

- [ ] **Step 1: Draft public-facing README content**
- [ ] **Step 2: Add a permissive open-source license**
- [ ] **Step 3: Ignore generated DOCX outputs and debug artifacts**
- [ ] **Step 4: Review docs for clarity and publishability**

### Task 2: Clean Repository State

**Files:**
- Remove: `_debug_output.docx`

- [ ] **Step 1: Remove generated debug artifact**
- [ ] **Step 2: Verify no ignored generated files remain**

### Task 3: Verify Release Readiness

**Files:**
- Test: `tests/progress-output-test.ps1`
- Test: `tests/table-autofit-test.ps1`
- Test: `tests/table-progress-output-test.ps1`

- [ ] **Step 1: Run regression tests**
- [ ] **Step 2: Confirm repository status and remaining manual decisions**
