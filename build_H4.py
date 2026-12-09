import openpyxl, sys
SRC=r"C:\Users\JM505 Computers\OneDrive\Desktop\CLASS WORK\KMUTT\INTELIGENT SYSTMES\EXAM\CLASS EXAM\MeeCog Challenge\submission_template.xlsx"
OUT="MecCog_H4_submission.xlsx"
wb=openpyxl.load_workbook(SRC)
ws=wb["Submission"]
H="In some types of non-Alzheimer's, non-aged human brain cells, APOE4 adheres more tightly to some recycling receptors than APOE3, impeding recycling."
ws["A2"]=H
NA="N/A"
rows=[]
def paper(doi,typ,pmid,pid): rows.append([None,doi,typ,pmid,pid]+[None]*14)
def f(fid,desc,quote,summ,rel,sysm,loc,eff,effp,p,pp,n,np_,cls,st):
    rows.append([None,None,None,None,fid,desc,quote,summ,rel,sysm,loc,eff,effp,p,pp,n,np_,cls,st])

NA="N/A"
paper("10.7554/eLife.40048","PubMed published","30375977","P1")
f("P1.F1","ApoE3 and ApoE4 bound the receptor Apoer2 with similar affinity (ApoE2 bound poorly) in a pull-down of naturally secreted ApoE isoforms by Apoer2-Fc. This does NOT support tighter receptor binding of ApoE4 at the level of the receptor ectodomain; the authors instead propose that ApoE4 is retained at endosomal pH.",
  "ApoE3 and ApoE4 bind Apoer2 with similar affinity, whereas ApoE2 binding to Apoer2 is poor.",
  "(APOE3 -> APOE4) -> (no change in Apoer2 binding affinity)","0.9",
  "Cell-free solid-phase / co-immunoprecipitation: Apoer2-Fc ectodomain on protein-G beads incubated with cell-derived (conditioned-media) human ApoE2/3/4 particles, 0-10 ug/ml; immunoblot for ApoE. Not human brain cells; neutral pH binding only, no endosomal pH.",
  "Fig 1A-B","qualitative","visual_only",NA,"not_found_in_source",NA,"not_found_in_source","1","2 strong")
f("P1.F2","In primary rat cortical neurons treated with conditioned media containing human ApoE3 or ApoE4 plus Reelin, surface Apoer2 (measured by surface biotinylation) re-appeared quickly with ApoE3 but was greatly delayed with ApoE4, i.e. ApoE4 impaired Apoer2 recycling.",
  "While Apoer2 quickly recycled in the presence of ApoE3, its reappearance on the cell surface was greatly delayed in the presence of ApoE4",
  "(APOE3 -> APOE4) -> (impaired Apoer2 recycling, lower surface Apoer2)","0.9",
  "Primary rat cortical neurons (not human) incubated 1 h with cell-derived human ApoE3 or ApoE4 particles, then Reelin 30 min; cell-surface biotinylation and immunoblot, surface/total ratio. Exogenous ApoE isoform particles, not isogenic genotype. Star level on panel not inspected, so P is only the minimum legend threshold.",
  "Fig 2B-C","qualitative","visual_only","<0.05","visual_only","3","printed_in_text","3","3 moderate")
f("P1.F3","Receptors that either do not bind ApoE (insulin receptor, transferrin receptor) or do not undergo Reelin-induced endocytosis (Lrp1, Ldlr) were not significantly affected by ApoE3 versus ApoE4, so the recycling block was selective for Apoer2 and not seen for Lrp1 or Ldlr in this assay.",
  "were not significantly affected by the presence of ApoE",
  "(APOE3 -> APOE4) -> (no change in surface Lrp1, Ldlr, IR, TfR)","0.7",
  "Primary rat cortical neurons with human ApoE3/ApoE4 conditioned media and Reelin; cell-surface biotinylation of Lrp1, Ldlr, insulin receptor, transferrin receptor. Rat neurons, not human. Authors note Lrp1/Ldlr do not respond to Reelin, so this is a limited test of the hypothesis for those receptors.",
  "Fig 2B-C","qualitative","visual_only",NA,"not_found_in_source","3","printed_in_text","3","3 moderate")
f("P1.F4","Co-immunoprecipitation of neuronal lysates showed longer retention of ApoE4 than ApoE3 in Apoer2-containing intracellular compartments, the readout closest to the idea that ApoE4 stays attached to its recycling receptor.",
  "prolonged retention of cell-derived ApoE4 compared to cell-derived ApoE3 in Apoer2-containing intracellular compartments",
  "(APOE3 -> APOE4) -> (longer ApoE-Apoer2 association in neurons)","0.9",
  "Primary rat cortical neurons incubated with cell-derived human ApoE3 or ApoE4; immunoprecipitation with anti-Apoer2 vs control IgG and anti-ApoE immunoblot; Student's t-test. Rat neurons, not human; star level on panel not inspected.",
  "Fig 2D-E","qualitative","visual_only","<0.05","visual_only","3","printed_in_text","3","3 moderate")
f("P1.F5","ApoE3 at physiological concentration (5 ug/ml) also impaired Apoer2 recycling, but only to a small extent, and EMD87580 prevented this; so the block is graded rather than ApoE4-exclusive.",
  "physiological concentrations of ApoE3 (5 µg/ml) also impaired Apoer2 recycling to a small, but significant extent",
  "(APOE3) -> (small impairment of Apoer2 recycling, less than APOE4)","0.5",
  "Primary rat cortical neurons, ApoE3 or ApoE4 conditioned media plus Reelin, with or without NHE inhibitor EMD87580 (3 uM); surface biotinylation. Rat neurons; one-way ANOVA with Dunnett; star level not inspected.",
  "Fig 4D-E","qualitative","visual_only","<0.05","visual_only","3","printed_in_text","5","4 weak")
f("P1.F6","The NHE inhibitor EMD87580 progressively restored Reelin-induced surface Apoer2 in ApoE4-treated neurons, and bafilomycin reversed the rescue; this implies the ApoE4 recycling block depends on endosomal pH, consistent with pH-dependent retention of ApoE4 on its receptor.",
  "Increasing concentrations progressively restored normal surface recycling of Apoer2 in the presence of ApoE4",
  "(EMD87580, lower endosomal pH) -> (restored Apoer2 recycling in presence of APOE4)","0.6",
  "Primary rat cortical neurons with ApoE4 conditioned media and Reelin; EMD87580 dose series; bafilomycin counter-experiment. Rescue/mechanism experiment; amiloride analogue may have off-target effects (authors confirmed NHE6 by shRNA, Fig 5-6). Rat neurons.",
  "Fig 4B-C","qualitative","visual_only","<0.05","visual_only","3","printed_in_text","5","4 weak")

paper("10.1016/j.cell.2024.10.027","PubMed published","39532095","P2")
f("P2.F1","Surface plasmon resonance with POPC-lipidated ApoE and the LDLR ectodomain gave KD = 9 nM for lipApoE4 and 16 nM for lipApoE3 (about 1.8-fold tighter for ApoE4, both high affinity), versus 800 nM for lipApoE2. This is at most a small E4 vs E3 difference in binding.",
  "SPR similarly revealed a high affinity LDLR binding for both lipApoE4 and lipApoE3 (KD = 9 nM and 16 nM, respectively)",
  "(APOE3 -> APOE4) -> (KD 16 nM -> 9 nM for LDLR, slightly tighter binding)","0.95",
  "Cell-free SPR, HEK293-derived lipidated human ApoE isoforms on biotinylated human LDLR ECD, 1:1 kinetic fit; not brain cells. Replicate number and any statistics not stated in text; Fig 1D.",
  "Fig 1D","qualitative","printed_in_text",NA,"not_found_in_source",NA,"not_found_in_source","1","2 strong")
f("P2.F2","In an HTRF binding assay lipApoE3 and lipApoE4 showed the same EC50 (about 13 nM) for LDLR ECD, i.e. no isoform difference in binding between E3 and E4, in contrast to the SPR KD values.",
  "lipApoE3 and lipApoE4 both exhibited high affinity binding, demonstrating a half maximum effective concentration (EC50) of ~13 nM",
  "(APOE3 -> APOE4) -> (no change in LDLR binding, EC50 ~13 nM)","0.9",
  "Cell-free HTRF, POPC-lipidated HEK293-derived human ApoE isoforms with LDLR ECD; 3 independent experiments per legend; not brain cells.",
  "Fig 1C","qualitative","printed_in_text",NA,"not_found_in_source","3","printed_in_text","1","2 strong")
f("P2.F3","In H4 neuroglioma cells, HAP1 cells and APOE-knockout human iPSC-derived astrocytes, one day of exposure to lipidated ApoE3 or ApoE4 reduced surface LDLR relative to lipApoE2 (impaired LDLR recycling). The text reports E3 and E4 together and does not describe an E4 vs E3 difference, so it shows recycling impairment by both rather than tighter E4 binding.",
  "incubation with lipApoE3/E4 significantly reduced surface LDLR relative to lipApoE2, revealing impaired LDLR recycling accompanying increased LDLR-mediated lipApoE uptake",
  "(lipApoE2 -> lipApoE3/E4) -> (lower surface LDLR, impaired LDLR recycling)","0.7",
  "Human iPSC-derived APOE-KO astrocytes (Fig 2C-D), plus H4 human neuroglioma and HAP1 cells; 10 ug/ml POPC-lipidated ApoE, 1 d, surface LDLR immunostaining. iAstrocyte panel chosen; replicate numbers and statistics not stated in text read. Comparator is ApoE2, not an E3 vs E4 contrast.",
  "Fig 2C-D","qualitative","visual_only",NA,"not_found_in_source",NA,"not_found_in_source","5","4 weak")
f("P2.F4","Lipidated ApoE3 aggregated least at both pH 7.4 and pH 4.5, while ApoE4 aggregated more at pH 4.5, a cell-free indication of isoform-dependent acid-induced aggregation (relevant to the idea of ApoE4 behaving differently in acidic compartments). Aggregation is at lysosomal pH 4.5, not endosomal pH, and was not tied to receptor binding.",
  "CE(20:4)-ApoE3 demonstrated the lowest aggregation at both pH 7.4 and pH 4.5",
  "(APOE3 -> APOE4) -> (more aggregation at pH 4.5)","0.3",
  "Cell-free ultracentrifugation pelleting assay of CE(20:4)/POPC-lipidated human ApoE isoforms after 4 d at 37 C, pH 7.4 vs 4.5; combined results from 3 independent experiments for 2 batches (Fig 5Q). No cells, no receptor.",
  "Fig 5O-Q","qualitative","visual_only",NA,"not_found_in_source","3","printed_in_text","5","4 weak")

paper("10.1073/pnas.0914984107","PubMed published","20547867","P3")
f("P3.F1","Pulse-chase of human ApoE particles in primary mouse cortical neurons showed that much more ApoE4 than ApoE2 or ApoE3 stayed inside the cells at every time point, i.e. delayed ApoE4 release (recycling).",
  "Substantially more ApoE4 was retained in intracellular compartments at all time points, confirming that impaired recycling of ApoE4 also occurs in primary neurons.",
  "(APOE3 -> APOE4) -> (impaired ApoE recycling, more intracellular ApoE)","0.8",
  "Primary embryonic cortical neurons from wild-type mice (not human); 3 ug/ml naturally secreted human ApoE2/3/4 lipoproteins, suramin wash then chase 30-120 min; immunoprecipitation and immunoblot. This is recycling of ApoE itself, not of a receptor.",
  "Fig 1A","qualitative","visual_only",NA,"not_found_in_source",NA,"not_found_in_source","3","3 moderate")
f("P3.F2","Exposure of primary mouse cortical neurons to ApoE4 for 15 min significantly decreased surface Apoer2, whereas ApoE2 and ApoE3 did not reduce it compared with control.",
  "ApoE4 significantly decreased surface expression of this",
  "(APOE3 -> APOE4) -> (lower surface Apoer2)","0.8",
  "Primary mouse cortical neurons (not human), 3 ug/ml human ApoE isoforms, 15 min; surface biotinylation, surface/total Apoer2; four independent experiments, unpaired t test. Star level (legend: *P < 0.05; **P < 0.01) not inspected, so P is the minimum threshold.",
  "Fig 1B","qualitative","visual_only","<0.05","visual_only","4","printed_in_text","3","3 moderate")
f("P3.F3","With Reelin-induced endocytosis, all ApoE isoforms reduced surface Apoer2, ApoE3 marginally and not significantly more than ApoE2, but ApoE4 gave a dramatic, highly significant reduction. Thus ApoE3 also lowers surface Apoer2 somewhat, ApoE4 much more.",
  "ApoE4 led to a dramatic and statistically highly significant reduction of Apoer2 at the neuronal cell surface",
  "(APOE3 -> APOE4) -> (greater reduction of surface Apoer2 after Reelin)","0.8",
  "Primary mouse cortical neurons (not human), 3 ug/ml human ApoE plus 2 ug/ml Reelin for 2 h; surface biotinylation. Replicate number for this panel not stated in text; star level (legend up to ***P < 0.001) not inspected.",
  "Fig 1C","qualitative","visual_only","<0.05","visual_only",NA,"not_found_in_source","3","3 moderate")

paper("10.7554/eLife.72034","PubMed published","34617884","P4")
f("P4.F1","In primary neurons from wild-type mouse littermates, ApoE-conditioned media plus Reelin reduced surface Apoer2 and AMPA/NMDA receptor subunits, with a stronger reduction for ApoE4 than ApoE3, replicating the ApoE4 recycling block of the starting paper.",
  "Receptor surface levels show a stronger reduction with ApoE4 than ApoE3.",
  "(APOE3 -> APOE4) -> (lower surface Apoer2 and glutamate receptors)","0.7",
  "Primary neurons from wild-type (Slc9a6+) mouse embryos, naturally secreted human ApoE3/ApoE4 plus Reelin, surface biotinylation; three independent experiments; one-way ANOVA with Dunnett. Mouse, not human; star level (*p<0.05, **p<0.01, ***p<0.005) not inspected.",
  "Fig 4C-F","qualitative","visual_only","<0.05","visual_only","3","printed_in_text","3","3 moderate")
f("P4.F2","In NHE6-knockout (Slc9a6-) mouse neurons, ApoE4-impaired Apoer2 recycling was completely restored and the small ApoE3 effect was also abolished, supporting an endosomal-pH-dependent block rather than a receptor-affinity difference.",
  "Apoer2 recycling was completely restored in Slc9a6- neurons treated with ApoE4",
  "(NHE6 loss, lower endosomal pH) -> (restored Apoer2 recycling with APOE4)","0.5",
  "Primary neurons from Slc9a6 germline-KO vs wild-type littermate mouse embryos, ApoE4 conditioned media plus Reelin; surface biotinylation, three independent experiments. Mouse, not human; rescue experiment.",
  "Fig 4C","qualitative","visual_only","<0.05","visual_only","3","printed_in_text","5","4 weak")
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
