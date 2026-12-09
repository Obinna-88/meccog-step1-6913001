import openpyxl, sys
SRC=r"C:\Users\JM505 Computers\OneDrive\Desktop\CLASS WORK\KMUTT\INTELIGENT SYSTMES\EXAM\CLASS EXAM\MeeCog Challenge\submission_template.xlsx"
OUT="MecCog_H3_submission.xlsx"
wb=openpyxl.load_workbook(SRC)
ws=wb["Submission"]
H="In some types of non-Alzheimer's, non-aged human brain cells, APOE4 undergoes increased aggregation in the endo-lysosome compared with APOE3."
ws["A2"]=H
NA="N/A"
rows=[]
def paper(doi,typ,pmid,pid): rows.append([None,doi,typ,pmid,pid]+[None]*14)
def f(fid,desc,quote,summ,rel,sysm,loc,eff,effp,p,pp,n,np_,cls,st):
    rows.append([None,None,None,None,fid,desc,quote,summ,rel,sysm,loc,eff,effp,p,pp,n,np_,cls,st])

paper("10.1016/j.cell.2024.10.027","PubMed published","39532095","P1")
f("P1.F1","Cell-free test of lipidated ApoE isoforms (POPC plus cholesteryl arachidonate, CE(20:4)): after 4 d at 37 C, ApoE was mostly soluble at pH 7.4 but abundant in the pelleted (aggregated) fraction at pH 4.5, the pH of lysosomes. ApoE3 aggregated least at both pH values; ApoE4 aggregated more than ApoE3 at pH 4.5 (ApoE2 was comparable to ApoE4 at pH 4.5 and highest at pH 7.4). The authors conclude that delivery into acidic endolysosomal compartments likely promotes aggregation. Only the direction is stated in the text; magnitude is not given.",
  "CE(20:4)-ApoE3 demonstrated the lowest aggregation at both pH 7.4 and pH 4.5, while CE(20:4)-ApoE2 exhibited the highest aggregation at pH 7.4 but comparable aggregation as CE(20:4)-ApoE4 at pH 4.5",
  "(APOE3 -> APOE4) -> (more aggregation at lysosomal pH 4.5, in vitro)","0.8",
  "Cell-free: recombinant human ApoE2/3/4 reconstituted into POPC/CE(20:4) lipoprotein particles, 4 d at 37 C at pH 7.4 or 4.5, ultracentrifugation, non-reduced SDS-PAGE of supernatant and pellet. Not in cells, so endo-lysosomal localisation is inferred from the acidic buffer; no cell type. Variability noted between two preparation batches. Supplement not read.",
  "Fig 5Q (also Fig 5O-P)","qualitative","visual_only",NA,"not_found_in_source","3","printed_in_text","3","3 moderate")
f("P1.F2","In APOE-knockout human iPSC-derived astrocytes given lipidated ApoE, internalized ApoE was found largely in LAMP1 (lysosomal) compartments. Overall ApoE internalization followed ApoE4 > ApoE3 > ApoE2, and the fraction of LAMP1-positive vesicles containing ApoE showed the same order (Mander's coefficients 0.497 +/- 0.090 for ApoE4, 0.410 +/- 0.049 for ApoE3, 0.266 +/- 0.045 for ApoE2). This shows more ApoE4 in lysosomes, not aggregation as such.",
  "ApoE isoform differences were manifested in the differential levels of internalized lipApoE (ApoE4 > ApoE3 > ApoE2), giving rise to the same isoform trend for LAMP1-positive vesicles containing ApoE immunoreactivity",
  "(APOE3 -> APOE4) -> (more ApoE in LAMP1-positive vesicles; aggregation not measured)","0.5",
  "APOE-KO human iPSC-derived astrocytes (iAstrocytes) treated with exogenous POPC-lipidated ApoE2/3/4; super-resolution imaging, Mander's coefficients of ApoE puncta with LAMP1. Exogenous ApoE added to KO cells, not endogenous expression; donor/AD status of the iPSC line not checked; error type for the +/- values not stated in the sentence; aggregation not assessed.",
  "Fig 2I","qualitative","printed_in_text",NA,"not_found_in_source",NA,"not_found_in_source","3","4 weak")
f("P1.F3","In human iPSC-derived NGN2 neurons treated with ApoE carrying arachidonate cholesteryl ester, lysosomal lipofuscin (an aggregated autofluorescent lysosomal pigment) accumulated in the order ApoE4 > ApoE3 > ApoE2, with the ApoE4 versus ApoE3 gap widening at 14 d and 21 d. Lipofuscin sat mostly in the cell body in LAMP1-positive lysosomes. It is a lipid-peroxidation product, not aggregated ApoE protein, so it is only a surrogate.",
  "After longer incubation (14 d and 21 d), a progressively larger difference between ApoE4 and ApoE3 emerged",
  "(APOE3 -> APOE4) -> (more lysosomal lipofuscin; ApoE aggregation not measured)","0.35",
  "Human iPSC-derived NGN2 iNeurons treated for up to 21 d with 20 ug/mL CE(20:4)/POPC-lipidated ApoE isoforms (exogenous ApoE); live imaging of autofluorescence. Lipofuscin is a surrogate with a known alternative route (lipid peroxidation), not an ApoE aggregation readout; K146E receptor-binding mutant and CE(18:1) controls blunted it. Supplement not read.",
  "Fig 5B","qualitative","visual_only",NA,"not_found_in_source",NA,"not_found_in_source","3","4 weak")
f("P1.F4","Lipidated ApoE4 without a peroxidation-prone polyunsaturated cholesteryl ester (POPC-only particles, or particles with CE(18:1)) showed only minimal aggregation at pH 4.5, so the acid-triggered aggregation seen in P1.F1 depends on the lipid cargo. The text gives this only for ApoE4 and the data are in a supplementary figure, which I did not read.",
  "POPC-lipApoE without CE(20:4) and CE(18:1)-lip ApoE4 that does not contain peroxidation-prone PUFA-CE showed minimal aggregation upon 37°C incubation at pH 4.5",
  "(ApoE4, no PUFA-CE) -> (minimal aggregation at pH 4.5)","0.3",
  "Cell-free recombinant human ApoE particles (POPC only, or CE(18:1)/POPC ApoE4), 37 C, pH 4.5, pelleting assay. Isoform comparison not stated for this condition. Supplementary figure not read.",
  "Fig S5L-M","qualitative","supplement_only",NA,"not_found_in_source",NA,"not_found_in_source","5","5 very weak")

paper("10.1016/j.immuni.2024.09.014","PubMed published","39419029","P2")
f("P2.F1","Abstract-only record (full text could not be opened; Immunity/ScienceDirect and repository copies blocked). The authors report fibrillary APOE aggregates, biochemically purified from a HaloTag-APOE knock-in mouse with Abeta amyloidosis and from human AD brain autopsies, which stain with beta-sheet dyes. The abstract does not say whether APOE4 and APOE3 differ, and the material is mouse and AD brain, not non-AD human cells.",
  "identify fibrillary aggregates of APOE in mice with amyloid-β (Aβ) amyloidosis and in human AD brain autopsies",
  "(APOE aggregation) -> (fibrillary APOE aggregates in Abeta mice and AD brain; isoform comparison not stated in abstract)","0.3",
  "HaloTag-APOE knock-in mouse crossed with Abeta amyloidosis models, and human AD brain autopsies; biochemical purification of APOE. Quote is from the abstract only. APOE isoform comparison, cell types and numbers not read because the full text was unavailable.",
  "N/A","N/A","full_text_unavailable",NA,"full_text_unavailable",NA,"full_text_unavailable","5","5 very weak")
f("P2.F2","Abstract-only record. APOE aggregates (beta-sheet dye positive) seeded Abeta amyloidosis within the endo-lysosomal system of microglia, in a process influenced by microglial lipid metabolism and JAK/STAT signalling; the authors propose that endocytic uptake and aggregation of APOE in microglia initiates plaque formation. This places APOE aggregation in the endo-lysosome but does not compare APOE4 with APOE3 in the abstract.",
  "These APOE aggregates that stained positive for β sheet-binding dyes triggered Aβ amyloidosis within the endo-lysosomal system of microglia",
  "(APOE aggregates) -> (Abeta seeding in microglial endo-lysosomes; isoform not stated in abstract)","0.3",
  "Transgenic HaloTag-APOE knock-in mouse and Abeta models plus human AD autopsy tissue, per abstract (microglial species/source not stated in abstract); not human, not APOE3 vs APOE4, AD-relevant model. Full text unavailable.",
  "N/A","N/A","full_text_unavailable",NA,"full_text_unavailable",NA,"full_text_unavailable","5","5 very weak")

paper("10.1080/15548627.2025.2576613","PubMed published","41103078","P3")
f("P3.F1","In lysosomes isolated (TMEM192-3xHA lysosome-IP, proteomics) from Neuro-2a cells expressing human APOE4, APOE itself was enriched compared with APOE3-expressing and APOE-knockout cells. This shows more APOE4 in lysosomes, not aggregation.",
  "we found that HsAPOE4-expressing lysosomes accumulated APOE itself",
  "(APOE3 -> APOE4) -> (more APOE protein in lysosomes; aggregation not measured)","0.45",
  "Mouse Neuro-2a neuroblastoma cell lines expressing human APOE3 or APOE4 (and APOE-null), lysosome immunoprecipitation proteomics. Not human, not primary brain cells; APOE amount in the lysosome is a surrogate for aggregation. Significance (p < 0.05 relative to both controls) taken from the Fig 3C legend; replicate number not stated in the text read.",
  "Fig 3C","qualitative","visual_only","<0.05","printed_in_text",NA,"not_found_in_source","3","4 weak")

paper("10.1021/bi2006702","PubMed published","21699199","P4")
f("P4.F1","Abstract-only record (ACS full text blocked, no PMC copy). In vitro with purified full-length apoE isoforms, aggregation beyond the tetramer was more evident at lower pH (pH 4.5 approximates lysosomes). The abstract does not state whether this differs between apoE4 and apoE3, only that other properties are isoform dependent.",
  "Aggregation beyond the tetrameric form is also more evident at lower pH values.",
  "(pH 7.4 -> pH 4.5) -> (more apoE aggregation beyond tetramer; isoform comparison not stated in abstract)","0.3",
  "Cell-free purified human apoE2/3/4 proteins, FRET measurements across pH; no cells. Quote from abstract; full text unavailable after trying DOI (blocked) and PubMed/PMC (no free copy).",
  "N/A","N/A","full_text_unavailable",NA,"full_text_unavailable",NA,"full_text_unavailable","5","4 weak")
f("P4.F2","Abstract-only record. Stability against urea denaturation at pH 4.5 was greater than at neutral pH and isoform dependent; the authors suggest apoE4 pathology may arise from altered properties at lysosomal pH. Stability is not aggregation, and the direction of the isoform difference is not in the abstract.",
  "Stability, as measured by urea denaturation at pH 4.5, is found to be considerably greater than that at neutral pH and to be isoform dependent.",
  "(APOE isoform) -> (isoform-dependent stability at pH 4.5; aggregation not measured)","0.2",
  "Cell-free purified human apoE isoforms, urea denaturation at pH 4.5 versus neutral. Quote from abstract; full text unavailable.",
  "N/A","N/A","full_text_unavailable",NA,"full_text_unavailable",NA,"full_text_unavailable","5","5 very weak")
r0=3
for i,r in enumerate(rows):
    for j,v in enumerate(r):
        if v is not None: ws.cell(r0+i,j+1,v)
# fill blanks with N/A on data rows
for i,r in enumerate(rows):
    rr=r0+i
    if r[4].count('.')==0:
        for c in range(6,20): ws.cell(rr,c,None)  # paper rows: finding cols empty
    else:
        for c in range(1,20):
            if c in (1,2,3,4): continue
            if ws.cell(rr,c).value is None: ws.cell(rr,c,NA)
m=wb["Method"]
vals={"B1":"6913001","B2":"obinna88","B3":"TODO-leader-email","B4":"TODO-public-repo-URL","B5":"TODO-commit-SHA","B6":"both","B7":"claude-sonnet-5-5"}
for k,v in vals.items(): m[k]=v
wb.save(OUT); print("saved",OUT)
