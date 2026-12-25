# Project: NTK Daily Work Hub
- **Current Version:** v0.24
- **Script ID:** 195qTjxqDE8LgSWWzklWSO2C3Y81fml5mXeWTnBNFHBcnw59ak2dl-z3Q
- **Deployment ID:** AKfycbzJ6FpT5hOdpoMHv5F_3my7DbTBZQNbKAI3CSQlTM215Jfb28y1ZFoN96LlFkc71djPew
- **Key Files:** Code.js, HubCore.js, Index.html, EnrollmentAnalysis.js, DropInvestigation.js, CombineComments.js, TeacherTracker.js, ReportDispatcher.js, CourseFeedback.js, Vault.js, MaterialStudio.js

## Recent Changes
- v0.24: Phase 1 — Added Global Test Mode (persisted toggle + persistent amber banner, redirects all outgoing emails to `jack.kwok@ntk.edu.hk` with `[TEST]` subject and intended To/CC header, blocks real teacher sheet sharing, preserves production Sent logs), added Tab 00 (`Settings & Directory`) with pre-seeded Staff Directory (18 Teachers, 4 ES Team, Accounts) auto-migrating Dropped Sheet links, reusable CC chip picker across Tabs 01/05/06, permanent tab badges (`01`–`08`, `00`) with custom tab renaming & reordering, HTML-escaped email tables, per-email error isolation, and fixed stray `</div>` in `Index.html`.
- v0.23: Fixed Material Studio question page-break splitting (`break-inside: avoid` on `.question-block`, `break-after: avoid` on `.q-header-row`, plus `\pagebreak`/`\newpage` support), added 6 built-in syllabi (IBDP 2025 Chem, Edexcel IAL Chem, Edexcel GCE A-Level 9CH0 Chem, CIE IGCSE 0620 Chem, Edexcel IGCSE 4CH1 Chem, CIE IGCSE 0653 Combined Science) with auto-matching on KLN Student Base course selection, and added a zero-code `+ Manage` Syllabus Manager modal persisted in UserProperties.
- v0.22: Fixed Material Studio PDF print lines (real border rows), added support for `\begin{center}`, `\begin{quote}`, and `\begin{table}` inside parts/MCQs, and equalized question/subpart spacing.
- v0.21: Added Tab 8 (Material Studio) — monochrome exam-board LaTeX renderer (KaTeX + mhchem) wired to KLN Student Base courses, UserProperties draft saving, and `.tex` export to `Gemini Made Materials / Material Studio`.
- v0.20: Tab 6 (Course Feedback) generates Master Summary + Completion Tracker + 1 tab per teacher with direct #gid links.
- v0.19: Tab 6 first-name greeting ("Dear Vincent,") + shared feedback sheet generator.
- v0.18: Tab 6 email table summarized to unique students.
- v0.17: Added Tab 7 (Quick Links & Credentials Vault) using UserProperties.

## Next Task / Open Issues
- Phase 2 (v0.25): Tab 5 (Report Dispatcher) upgrades — preview modal table clipping fix, Include Table toggle, column & row checkboxes, smart Original Teacher auto-hide, Session & Teacher lesson-count filters, persisted Materials Sent tracker.
- Phase 3 (v0.26): Tab 6 (Course Feedback) upgrades — restore Generate & Share Feedback Sheet (`Master Summary` QUERY formula, `Completion Tracker`, per-teacher `#gid` tabs), `Dear <FirstName>,` greeting, unique-student summary table, Section 3 batch filters.
- Phase 4 (v0.27): Teaching Score & Sales Data Base auto-download/upload integration (Tab 09).