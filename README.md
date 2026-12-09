# Method

MecCog Step 1 submission.

- **Team:** 6913001
- **Hypothesis:** H1-H5 (one spreadsheet each; this README covers all five)
- **Submission date:** 2026-12-09

## 1. Who did the work
A person and agents (`both`). Claude, run in Claude Code, searched, read full texts and drafted rows. One agent handled H1 plus coordination; four sub-agents (same model) each built one of H2, H3, H4, H5 independently. The person directed the work and is responsible for the submission.

## 2. Model and version
claude-sonnet-5-5 for the main agent and all four sub-agents, run in the Claude desktop app (Claude Code).

## 3. How papers were found
Each hypothesis started from its given reference paper, then PubMed, Europe PMC and web searches by gene/protein/cell-type terms (e.g. "APOE4 AND ARF6", "APOE4 AND Rab35", "APOE4 AND (lysosome OR endosome) AND iPSC", "apoE4 AND impaired recycling", "APOE4 astrocytes endosomal pH NHE6"). Searches that returned only reviews or nothing useful: H2 "APOE4 AND (Rab4 OR Rab11 OR recycling endosomes)" (mostly reviews); H3 "apolipoprotein E4 aggregation lysosome", "apoE4 aggregation acidic pH", "APOE4 organoids apoE aggregates" (nothing); H4 "apoE4 AND recycling AND LRP1" (one review); H1 iPSC endosomal-pH search (no suitable study). Several Europe PMC queries returned HTTP 503 and were not retried. No systematic cited-by/references search was run for any hypothesis.

## 4. How full text was obtained
Full text via PMC (browser, article text) for all papers except: H5 starting paper (Lee 2023, Cell Rep) and H3 starting paper (Kaji 2024, Immunity) and one H3 Biochemistry 2011 paper, which could not be reached (publisher pages returned 403/Cloudflare challenges; not in PMC); for these only the PubMed abstract was used and statistics are marked full_text_unavailable. Supplements were not read; values that live only there are marked not_found_in_source or supplement_only. Roughly 3 of 19 paper entries were unreachable in full text.

## 5. What a human checked
The agent compared every quote in all five spreadsheets, word for word, with the full text (PMC) or the PubMed abstract of its source paper, and compared all DOIs and PubMed IDs; all matched. It also spot-checked a sample of P values, sample sizes and panel labels against figure legends and text (all of H1; a sample for H2-H5). Directness class, strength, relevance scores and the star-based P values were not independently checked. The person ran the official validator on the H1 spreadsheet and directed the work. The person has not yet re-read every finding against the papers, so treat the findings as agent-extracted and only partly human-verified.

## 6. Anything else
- Effect sizes in pH units cannot be entered in the effect-size field, so are recorded as "qualitative" with the value in the description.
- Where only significance stars were in the text/legend, P values are recorded as the lowest legend threshold with visual_only; the figure images themselves were not inspected.
- Contradicting and null findings are included deliberately (e.g. H4 binding similar for E3/E4; H3 lysosomal activity unchanged).
- Few papers show human, non-AD brain cells; most use mouse/rat or non-brain human cells, noted in Experimental system.
- Coverage is deliberately small (3-5 papers per hypothesis), not exhaustive; H3 is the thinnest.

## Code and prompts
build.py (H1), build_H2.py ... build_H5.py write each workbook from the official template.
