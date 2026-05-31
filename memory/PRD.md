# PRD — PPT → RAG DOCX Converter (standalone Python utility)

## 1. Original Problem Statement
Build a standalone Python utility that turns a PowerPoint deck into a
RAG-optimized DOCX document. Per the user's prompt template, the tool must
analyze each slide (text + tables + charts + speaker notes + images),
preserve every numeric value and image-only insight, and emit a structured
document with Executive Summary, Detailed Knowledge Extract, Visual Analysis,
Key Facts, Entities, Topics, Retrieval Chunk, Metadata, plus presentation-level
summary, glossary, and master knowledge summary.

## 2. User Choices (gathered via ask_human)
- LLM provider/model: **OpenAI GPT-5.2** (vision-capable)
- API key: **Emergent Universal LLM Key by default**, with GUI option to switch to user's own key later
- Run mode: **Simple Tkinter GUI**
- Output: **DOCX only**
- Images: **analyzed inline and described**, not saved separately

## 3. Architecture
```
ppt_to_rag/
├── main.py         Tkinter GUI (file pickers, LLM settings, progress, log)
├── extractor.py    python-pptx: text, tables, charts, notes, images
│                   (images normalized → PNG/JPEG, ≤1600px, base64)
├── analyzer.py     emergentintegrations.LlmChat with vision; one session per
│                   slide; rolling cross-slide context; master/glossary pass
├── generator.py    python-docx: cover page + Markdown→DOCX renderer
├── requirements.txt
└── README.md
```
- Config persisted at `~/.ppt_to_rag/config.json` (provider, model, custom key,
  Emergent toggle).
- Threaded worker keeps the GUI responsive; progress + log update live.

## 4. Core Requirements (static)
- Slide-by-slide structured output per the supplied prompt template.
- Never omit numeric values or image-only insights (vision model used).
- Each slide's Retrieval Chunk must be self-contained.
- Presentation-level: Executive Summary, Key Themes, Decisions, Risks,
  Recommendations, Global Glossary, Master Knowledge Summary.
- GUI must support swapping Emergent key for the user's own key.

## 5. What's Implemented (Jan 2026)
- [x] Python utility skeleton in `/app/ppt_to_rag/`
- [x] PPTX extraction: text, tables, charts, speaker notes, grouped shapes,
      embedded images (transcoded to PNG/JPEG, resized).
- [x] Vision analysis pipeline using `emergentintegrations` + GPT-5.2;
      per-slide session, rolling context window of last 8 slides.
- [x] Master summary + glossary generation pass.
- [x] DOCX renderer with cover page, headings, bullets, bold/italic.
- [x] Tkinter GUI with input/output pickers, Emergent toggle, custom-key
      field with show/hide, model dropdown, progress bar, scrollable log,
      "Open Output Folder" button, config persistence.
- [x] End-to-end smoke test: synthetic 2-slide deck (text + table + bar chart
      image) → GPT-5.2 correctly extracted chart values (2.3, 3.1, 4.0, 4.8 M)
      and computed 108.7% growth; produced 41 KB DOCX with 139 paragraphs.

## 6. Prioritized Backlog
- P1: Convert non-PPTX inputs (.ppt, .odp) by shelling out to LibreOffice.
- P1: Optional sidecar Markdown export.
- P2: Save extracted images to a folder (currently inline-only).
- P2: Parallelize per-slide LLM calls (with rate-limit awareness).
- P2: PyInstaller spec to ship a single `.exe` / `.app`.
- P2: Resume/checkpoint for very large decks.
- P3: Custom prompt-template editor inside the GUI.

## 7. Next Tasks
- Ship to user, gather feedback on a real deck.
- Decide whether to add `.ppt`/`.odp` support next.
