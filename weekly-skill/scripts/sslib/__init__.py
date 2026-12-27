"""Deterministic pipeline for the academic-slides skill.

Modules:
    core         shared utilities (IO, hashing, numbers, text metrics, issues)
    intake       input discovery, workorder interpretation, template profiling
    evidence     PDF/text/table → evidence index, figure extraction, outline
    plan         slide_plan schema, validation (evidence + numeric audit), auto-plan
    deck         PPTX build/edit via python-pptx (template inheritance, notes)
    versioning   page-level fingerprints, diff, change records, rollback
    render       LibreOffice PDF export, PNG previews, PDF inspection
    finalize     compliance checks and result.json assembly
    static_qa    adapted static PPTX package QA (from academic-ppt-cn qa_pptx.py)
    selftest     synthetic end-to-end self test
"""

__version__ = "1.0.0"
