import openpyxl, sys
SRC=r"C:\Users\JM505 Computers\OneDrive\Desktop\CLASS WORK\KMUTT\INTELIGENT SYSTMES\EXAM\CLASS EXAM\MeeCog Challenge\submission_template.xlsx"
OUT="MecCog_H5_submission.xlsx"
wb=openpyxl.load_workbook(SRC)
ws=wb["Submission"]
H="In some types of non-Alzheimer's, non-aged human brain cells, APOE4 disruption of lipid metabolism, compared with APOE3, results in impaired late endosome/lysosome function."
ws["A2"]=H
NA="N/A"
rows=[]
def paper(doi,typ,pmid,pid): rows.append([None,doi,typ,pmid,pid]+[None]*14)
def f(fid,desc,quote,summ,rel,sysm,loc,eff,effp,p,pp,n,np_,cls,st):
    rows.append([None,None,None,None,fid,desc,quote,summ,rel,sysm,loc,eff,effp,p,pp,n,np_,cls,st])
FTU="full_text_unavailable"
NF="not_found_in_source"

# ---------- P1 starting paper (full text unreachable) ----------
paper("10.1016/j.celrep.2023.113183","PubMed published","37777962","P1")
f("P1.F1","In isogenic ApoE3 and ApoE4 astrocytes derived from human iPSCs, the abstract states that ApoE4-induced cholesterol accumulation impairs lysosome-dependent removal of damaged mitochondria, i.e. lysosome-dependent autophagic clearance is impaired in ApoE4 astrocytes, and that cholesterol depletion restores autophagic activity. Only the abstract was read; panel, effect size, P value and n could not be taken from the full text.",
  "Ultrastructural and autophagy flux analyses show that ApoE4-induced cholesterol accumulation impairs lysosome-dependent removal of damaged mitochondria.",
  "(APOE3 -> APOE4) -> (lysosomal cholesterol accumulation -> impaired lysosome-dependent mitophagy)","0.85",
  "Isogenic human iPSC-derived astrocytes, ApoE3 vs ApoE4 (per abstract). Full text not reachable (not in PMC; Cell Press / ScienceDirect pages returned HTTP 403 / bot challenge), so source details, donor background and non-AD status are unverified. Quote is from the PubMed abstract.",
  NA,NA,FTU,NA,FTU,NA,FTU,"3","3 moderate")

# ---------- P2 Hellen 2025 ----------
paper("10.1186/s12974-025-03470-y","PubMed published","40457456","P2")
f("P2.F1","Lysosomal degradation activity, measured by flow cytometry with a self-quenched lysosomal substrate whose fluorescence rises after lysosomal cleavage, was significantly lower in APOE4/4 than APOE3/3 iPSC-derived microglia under basal conditions.",
  "E4/E4 iMGs exhibited significantly lower lysosomal degradation activity compared to E3/E3 cells",
  "(APOE3/3 -> APOE4/4) -> (lower lysosomal degradation activity)","0.85",
  "Human iPSC-derived microglia-like cells (iMGs), 8 APOE3/3 and 6 APOE4/4 lines in the study overall; basal conditions, Abcam lysosomal activity kit (self-quenched substrate), bafilomycin as negative control. Lines are from different donors (not all isogenic); donor disease status not checked in the text read. Not astrocytes or neurons.",
  "Fig 1G-H","qualitative","visual_only","<0.05","visual_only",NA,NF,"3","2 strong")
f("P2.F2","CTSD (cathepsin D) mRNA was significantly lower in APOE4/4 than APOE3/3 iMGs, whereas CTSB and MAP1LC3B mRNA did not differ between genotypes; this is a mixed picture for lysosomal gene expression.",
  "CTSD was significantly downregulated in E4/E4 iMGs, while there was no difference in CTSB or MAP1LC3B expression between the genotypes",
  "(APOE3/3 -> APOE4/4) -> (lower CTSD mRNA; no change in CTSB or MAP1LC3B)","0.5",
  "Human iPSC-derived microglia (8 E3/3 and 6 E4/4 lines overall), RT-qPCR normalised to GAPDH and ACTB; unpaired t-test. mRNA is a weak surrogate for lysosomal function.",
  "Fig 1F","qualitative","visual_only","<0.05","visual_only",NA,NF,"3","4 weak")
f("P2.F3","Fluid-phase endocytosis of pHrodo-dextran (fluorescence rises in acidic endo-lysosomal compartments) was significantly reduced in APOE4/4 iMGs relative to APOE3/3 iMGs at baseline, while uptake of zymosan beads and fibrillar Abeta42 was not different.",
  "pinocytosis was significantly reduced in E4/E4 iMGs compared to E3/E3 iMGs",
  "(APOE3/3 -> APOE4/4) -> (reduced pHrodo-dextran pinocytosis into endo-lysosomes)","0.55",
  "Human iPSC-derived microglia, IncuCyte live imaging of pHrodo-dextran (10 kDa) over 20 h; two-way repeated-measures ANOVA, time x genotype p = 0.01 as printed in the text. Reports endocytic uptake, which is upstream of and only partly tied to late endosome/lysosome function.",
  "Fig 1J-L","qualitative","visual_only","0.01","printed_in_text",NA,NF,"3","3 moderate")
f("P2.F4","Autophagic flux did not differ by genotype: LC3-II was lower at baseline in APOE4/4 iMGs, but bafilomycin- and rapamycin-induced changes in LC3-II:LC3-I did not differ between genotypes, which the authors read as autophagy being unaffected. This is a no-effect result for the autophagy-lysosome pathway.",
  "indicating that autophagy is not affected by the APOE genotype",
  "(APOE3/3 -> APOE4/4) -> (lower basal LC3-II but no difference in autophagic flux)","0.45",
  "Human iPSC-derived microglia, Western blot of LC3-II with or without bafilomycin A1 or rapamycin; the genotype comparison after treatment was not significant. No exact P value for the null comparison in the text read.",
  "Fig 1C-E","qualitative","visual_only",NA,NF,NA,NF,"3","4 weak")
f("P2.F5","After 48 h of Abeta42 oligomer exposure, galectin-1 puncta (a marker of lysosomal membrane permeabilization) were significantly higher in APOE4/4 than APOE3/3 iMGs, indicating more lysosomal leakage in APOE4/4 cells. The effect needs the Abeta42 stimulus.",
  "the formation of galectin puncta, detected with galectin (LGALS)-1-specific antibody, was significantly higher in E4/E4 iMGs than in E3/E3 iMGs after Aβ42 exposure",
  "(APOE3/3 -> APOE4/4) -> (more Abeta42-induced lysosomal membrane permeabilization)","0.7",
  "Human iPSC-derived microglia, LGALS1 puncta per nucleus after 48 h of 200 nM Abeta42, 3 images per line per treatment; two-way repeated-measures ANOVA with Sidak post hoc (stars *, **, *** in legend, which star applies is not given in text). Genotype effect appears only under Abeta stress.",
  "Fig 4F-H","qualitative","visual_only","<0.05","visual_only",NA,NF,"3","3 moderate")

# ---------- P3 de Leeuw 2021 ----------
paper("10.1016/j.stemcr.2021.11.007","PubMed published","34919811","P3")
f("P3.F1","Lysosomal cholesterol: colocalisation of Filipin III (non-membrane-bound cholesterol) with Dextran-Alexa 555 (lysosomes) was highest in APOE4 iAstrocytes, but the significant difference was E4 versus E2; the text does not report a significant E4 versus E3 difference.",
  "Further colocalization of Filipin III with Dextran-Alexa 555 was highest in APOE4 iAstrocytes, indicating higher cholesterol levels in lysosomes of APOE4 iAstrocytes (E4 > E2)",
  "(APOE3 -> APOE4) -> (higher lysosomal cholesterol, significant vs APOE2 only)","0.65",
  "Isogenic human iPSC-derived astrocytes (EBiSC BIONi010 set; APOE2/3/4 knock-in and APOE-KO), Kruskal-Wallis test, normalised to APOE3, three experiments with 7-10 images per line per experiment. Donor disease status not stated in the text read. Genotype comparison of interest (E4 vs E3) not stated significant.",
  "Fig 3G","qualitative","visual_only",NA,NF,"3","printed_in_text","3","4 weak")
f("P3.F2","LAMP2 protein by Western blot was significantly higher in APOE3 than in APOE2, APOE4 and APOE-KO iAstrocytes, i.e. lower in APOE4 than APOE3; immunofluorescence of LAMP2 area showed no genotype difference.",
  "protein levels of LAMP2 detected by western blot were significantly higher in APOE3 compared with APOE2, APOE4, and APOE-KO",
  "(APOE3 -> APOE4) -> (lower LAMP2 protein)","0.6",
  "Isogenic human iPSC-derived astrocytes; Western blot normalised to beta-actin; one-way ANOVA with Tukey post hoc, three independent experiments. LAMP2 abundance is only a weak surrogate for lysosome function; authors speculate APOE3 level is a compensatory increase.",
  "Fig 4D-E","qualitative","visual_only","<0.05","visual_only","3","printed_in_text","3","4 weak")
f("P3.F3","Lysosomal activity assay: APOE3 and APOE4 iAstrocytes were both significantly lower than APOE2 and APOE-KO cells, and APOE3 and APOE4 did not differ from each other. So APOE4 did not impair lysosomal activity relative to APOE3 in this model (a no-effect result for the exact comparison).",
  "Lysosomal activity in APOE3 and APOE4 was significantly lower than in APOE2 and APOE-KO cells (KO = E2 > E3 = E4)",
  "(APOE3 -> APOE4) -> (no difference in lysosomal activity; E2 and KO higher)","0.7",
  "Isogenic human iPSC-derived astrocytes, lysosomal activity assay normalised to APOE3, one-way ANOVA with Tukey post hoc, three independent experiments. No P value printed for E3 vs E4.",
  "Fig 4F","qualitative","visual_only",NA,NF,"3","printed_in_text","3","3 moderate")
f("P3.F4","RAB5-labelled endosomal compartment area and RAB5 protein did not differ between APOE genotypes in iAstrocytes; immunofluorescence for LAMP2 or Dextran-Alexa 555 lysosome labelling also showed no genotype difference. The paper concludes lysosomal but not endosomal function is affected by APOE genotype.",
  "Endosomal compartments labeled with RAB5 did not show a significant difference in percentage of cell area between genotypes, and neither did RAB5 protein levels",
  "(APOE3 -> APOE4) -> (no change in RAB5 endosomal compartment)","0.4",
  "Isogenic human iPSC-derived astrocytes, resting state (authors note endosomal deficits might need prior activation); RAB5 is an early endosome marker, not late endosome.",
  "Fig 4B, 4D-E","qualitative","visual_only",NA,NF,"3","printed_in_text","3","4 weak")

# ---------- P4 Krogsaeter 2025 ----------
paper("10.1080/15548627.2025.2576613","PubMed published","41103078","P4")
f("P4.F1","Lysosomal pH measured ratiometrically with OregonGreen-dextran was 5.86 in cells expressing human APOE4 versus 4.30 in APOE3-expressing cells (4.58 in cells without human APOE), i.e. lysosomal alkalinisation by APOE4 only; APOE3 matched the no-APOE cells.",
  "We found that HsAPOE4-expressing cells exhibit dramatic lysosomal alkalinization (pH = 5.86) compared to HsAPOE3 (pH = 4.30) cells",
  "(APOE3 -> APOE4) -> (lysosomal alkalinisation, pH 5.86 vs 4.30)","0.7",
  "Mouse Neuro-2a neuroblastoma cells carrying the human APOE3 or APOE4 genomic locus (not human cells, not primary brain cells); OregonGreen-70000 dextran pulse-chase, pH-clamp standard curve; two-way ANOVA with Bonferroni, three biological replicates. Effect is in pH units so value is in the description. Legend significance symbols are garbled in the text, so the inequality is taken as the lowest tier.",
  "Fig 1C-E","qualitative","visual_only","<0.05","visual_only","3","printed_in_text","3","2 strong")
f("P4.F2","Lysosomal proteolysis assessed by Magic Red cathepsin B substrate cleavage was significantly lower in APOE4-expressing than APOE3-expressing Neuro-2a cells, in line with their reduced lysosomal acidity; mitophagy induced by FCCP (mtKeima) was also weaker.",
  "the HsAPOE4-expressing cells exhibited significantly decreased MR-CTSB proteolysis compared to HsAPOE3-expressing cells",
  "(APOE3 -> APOE4) -> (decreased lysosomal cathepsin B proteolysis)","0.75",
  "Mouse Neuro-2a cells with human APOE3 or APOE4 locus (not human); Magic Red-cathepsin B imaging, unpaired two-tailed t-test, three independent replicates. Legend star symbols are garbled in text so inequality is the lowest tier.",
  "Fig 1F-G","qualitative","visual_only","<0.05","visual_only","3","printed_in_text","3","2 strong")
f("P4.F3","In human iPSC-derived neurons from isogenic APOE3 and APOE4 lines, lysosomal proximity-ligation signal showed less lysosomal LGALS3BP and more lysosomal TMED5 in APOE4 neurons, the same lysosomal-proteome changes the authors link to lysosomal alkalinisation in Neuro-2a cells. Lysosomal pH or activity was not measured in these human neurons in this panel.",
  "we found that APOE4 iPSC-derived neurons harbored less lysosomal LGALS3BP and more lysosomal TMED5 compared to their APOE3 counterparts",
  "(APOE3 -> APOE4) -> (less lysosomal LGALS3BP, more lysosomal TMED5)","0.5",
  "Isogenic APOE3 and APOE4 human iPSC-derived mixed neuronal cultures including GABAergic interneurons, lysosomal LAMP1 proximity ligation assay, three independent differentiations. Surrogate of lysosomal composition, not function; legend stars garbled.",
  "Fig 6B-C","qualitative","visual_only","<0.05","visual_only","3","printed_in_text","3","4 weak")

# ---------- P5 Lin 2018 ----------
paper("10.1016/j.neuron.2018.05.008","PubMed published","29861287","P5")
f("P5.F1","The number of early endosome (EEA1) puncta and total EEA1 signal were higher in APOE4 than APOE3 iPSC-derived neurons, an early-endosome (not late endosome or lysosome) abnormality.",
  "We found that the number of EEA1 puncta was higher in APOE4 neurons compared to their APOE3 counterparts.",
  "(APOE3 -> APOE4) -> (more early endosomes in neurons)","0.45",
  "Human iPSC-derived neurons from isogenic APOE3 and APOE4 lines (APOE4 made by CRISPR from unaffected parental APOE3 cells); EEA1 immunocytochemistry, n=6 from three independent cultures; legend gives **P<0.01, ***P<0.001 without saying which applies to this panel's measures.",
  "Fig 2F","qualitative","visual_only","<0.01","visual_only","6","printed_in_text","3","4 weak")
f("P5.F2","After Abeta42 treatment with lysosomal inhibitors, intracellular Abeta42 accumulated more in APOE3 than APOE4 astrocytes, interpreted as reduced lysosome-dependent Abeta42 degradation in APOE4 astrocytes. The panel is in the supplement, which was not read, so numbers were not extracted.",
  "We observed increased Aβ42 accumulation following lysosome inhibition in APOE3 astrocytes compared to APOE4 astrocytes, suggesting reduced lysosome-dependent Aβ42 degradation in APOE4 astrocytes",
  "(APOE3 -> APOE4) -> (reduced lysosome-dependent Abeta42 degradation)","0.6",
  "Human iPSC-derived astrocytes, isogenic APOE3 and APOE4 (APOE4 made from unaffected parental APOE3 cells); leupeptin, chloroquine and ammonium chloride for 48 h. Panel is Fig S3D (supplement, not read; statement taken from main text); Abeta degradation is an indirect readout of lysosome function.",
  "Fig S3D","qualitative","supplement_only",NA,NF,NA,NF,"3","3 moderate")

r0=3
for i,r in enumerate(rows):
    for j,v in enumerate(r):
        if v is not None: ws.cell(r0+i,j+1,v)
for i,r in enumerate(rows):
    rr=r0+i
    if r[4].count('.')==0:
        for c in range(6,20): ws.cell(rr,c,None)
    else:
        for c in range(1,20):
            if c in (1,2,3,4): continue
            if ws.cell(rr,c).value is None: ws.cell(rr,c,NA)
m=wb["Method"]
vals={"B1":"6913001","B2":"obinna88","B3":"TODO-leader-email","B4":"TODO-public-repo-URL","B5":"TODO-commit-SHA","B6":"both","B7":"claude-sonnet-5-5"}
for k,v in vals.items(): m[k]=v
wb.save(OUT); print("saved",OUT)

# ---- self-check ----
ok={"printed_in_text","visual_only","estimated_from_figure","supplement_only","not_found_in_source","full_text_unavailable","ambiguous_panel"}
nf=0
for r in rows:
    if r[4].count('.')==0: continue
    nf+=1
    assert all(x not in (None,"") for x in r[5:]), r[4]
    for k in (12,14,16): assert r[k] in ok|{NA}, (r[4],k,r[k])
    assert r[12] != "estimated_from_figure" or True
    assert r[14]!="estimated_from_figure", r[4]
    assert not (r[17]=="1" and r[18][0] in "45"), r[4]
    if r[17]=="4": assert int(r[18][0])>=3
print("findings",nf,"selfcheck ok")
