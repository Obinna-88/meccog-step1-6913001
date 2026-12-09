import openpyxl, sys
SRC=r"C:\Users\JM505 Computers\OneDrive\Desktop\CLASS WORK\KMUTT\INTELIGENT SYSTMES\EXAM\CLASS EXAM\MeeCog Challenge\submission_template.xlsx"
OUT="MecCog_H2_submission.xlsx"
wb=openpyxl.load_workbook(SRC)
ws=wb["Submission"]
H="In some types of non-Alzheimer's, non-aged human brain cells, for example astrocytes, APOE4 causes impaired ARF6-related recycling of receptors between the cell surface and the endosome, compared with APOE3."
ws["A2"]=H
NA="N/A"
rows=[]
def paper(doi,typ,pmid,pid): rows.append([None,doi,typ,pmid,pid]+[None]*14)
def f(fid,desc,quote,summ,rel,sysm,loc,eff,effp,p,pp,n,np_,cls,st):
    rows.append([None,None,None,None,fid,desc,quote,summ,rel,sysm,loc,eff,effp,p,pp,n,np_,cls,st])

paper("10.1523/JNEUROSCI.1400-19.2019","PubMed published","31641056","P1")
f("P1.F1","ARF6 protein, a regulator of ABCA1 recycling versus late-endosome routing, was higher in primary astrocytes from ApoE4 targeted-replacement mice than from ApoE3 mice (Western blot).",
  "We found greater protein levels of ARF6 in ApoE4 primary astrocytes compared with ApoE3 primary astrocytes",
  "(APOE3 -> APOE4) -> (higher ARF6 protein -> ABCA1 diverted from recycling)","0.85",
  "Primary astrocytes cultured from ApoE3-TR and ApoE4-TR mice (human APOE knock-in, young cultured cells); Western blot, 3 independent experiments. Mouse, not human, cells; ARF6 level is a surrogate for impaired ARF6-related recycling (activity not measured here). Stars not individually inspected; legend gives only ***p<0.001.",
  "Fig 1H-I","qualitative","visual_only","<0.001","visual_only","3","printed_in_text","3","3 moderate")
f("P1.F2","Plasma-membrane ABCA1 was lower in ApoE4 than ApoE3 primary astrocytes while total ABCA1 was unchanged, consistent with reduced recycling of ABCA1 to the cell surface.",
  "membrane ABCA1 levels were significantly lower in ApoE4 primary astrocytes compared with ApoE3",
  "(APOE3 -> APOE4) -> (lower surface ABCA1, reduced recycling to membrane)","0.9",
  "Primary astrocytes from ApoE3-TR and ApoE4-TR mice; membrane fraction Western blot (Na/K ATPase loading control), 3 independent experiments. Mouse cells; surface level is a surrogate for recycling. Stars not individually inspected; legend gives only ***p<0.001.",
  "Fig 1E-F","qualitative","visual_only","<0.001","visual_only","3","printed_in_text","3","3 moderate")
f("P1.F3","Total ABCA1 mRNA and protein did not differ between ApoE3 and ApoE4 primary astrocytes (so lower surface ABCA1 is not due to expression). In contrast, immortalized ApoE4 astrocytes did show lower total ABCA1 mRNA and protein, which the authors attribute possibly to cell age.",
  "ABCA1 mRNA and total protein levels did not differ between ApoE3 and ApoE4 primary astrocytes",
  "(APOE3 -> APOE4) -> (no change in total ABCA1 in primary astrocytes)","0.4",
  "Primary astrocytes from ApoE3-TR and ApoE4-TR mice; qRT-PCR and Western blot. Control/no-effect finding for expression; mouse cells. Immortalized ApoE4 astrocytes (Fig 1A-C) showed decreased total ABCA1.",
  "Fig 1D, 1G","qualitative","visual_only",NA,"ambiguous_panel","3","printed_in_text","5","4 weak")
f("P1.F4","In human HeLa cells expressing GFP-ABCA1, brief exposure to recombinant ApoE4 increased ABCA1 colocalization with the late-endosome/lysosome marker LAMP2 and decreased colocalization with the recycling-endosome marker Rab11 relative to recombinant ApoE3, i.e. less recycling.",
  "Greater colocalization of ABCA1 with the late endosome marker LAMP2 and lower colocalization with the recycling endosome marker Rab11 were observed in cells treated with rApoE4 compared with rApoE3",
  "(rApoE3 -> rApoE4) -> (ABCA1 shifted from recycling endosome to late endosome)","0.8",
  "HeLa cells (human, non-brain cervical cancer line) stably expressing ABCA1-GFP, 0.2 uM recombinant ApoE3 or ApoE4 for 30 min; confocal colocalization. Exogenous recombinant isoforms used as surrogate for genotype; not astrocytes; the receptor is ABCA1 only.",
  "Fig 2A-D","qualitative","visual_only","<0.001","visual_only",NA,"not_found_in_source","2","3 moderate")
f("P1.F5","ARF6 knockdown by siRNA in ApoE4 primary astrocytes significantly raised ABCA1-mediated cholesterol efflux, supporting ARF6 as the cause of the ApoE4 ABCA1 trafficking/function deficit (rescue; APOE genotype not varied).",
  "Knockdown of ARF6 by siRNA resulted in significant increase in cholesterol efflux in ApoE4 primary astrocytes after 4 and 24 h",
  "(ARF6 knockdown) -> (higher cholesterol efflux in APOE4 astrocytes)","0.5",
  "ApoE4-TR mouse primary astrocytes, ARF6 siRNA vs scrambled siRNA, 3H-cholesterol efflux at 4 h and 24 h. Rescue experiment; mouse cells; efflux is a functional surrogate. Panel stars not resolved (legend lists ** and ***).",
  "Fig 3C-E","qualitative","visual_only",NA,"ambiguous_panel",NA,"not_found_in_source","5","4 weak")
f("P1.F6","ApoE4 primary astrocytes had lower ABCA1-mediated cholesterol efflux than ApoE3 astrocytes at 4 h and 24 h, a functional consequence of lower surface ABCA1.",
  "lower plasma membrane ABCA1 expression and recycling observed in ApoE4 primary astrocytes were associated with lower cholesterol efflux at 4 h",
  "(APOE3 -> APOE4) -> (lower ABCA1 cholesterol efflux)","0.5",
  "Primary astrocytes from ApoE3-TR and ApoE4-TR mice; 3H-cholesterol efflux to BSA-containing medium, normalized to ApoE3. Downstream functional readout, not recycling itself; mouse cells. Panel stars not resolved (legend lists ** and ***).",
  "Fig 3A-B","qualitative","visual_only",NA,"ambiguous_panel",NA,"not_found_in_source","5","4 weak")

paper("10.7554/eLife.40048","PubMed published","30375977","P2")
f("P2.F1","In primary rat cortical neurons, Reelin-induced endocytosis was followed by quick return of surface Apoer2 in the presence of ApoE3, but this recycling to the surface was greatly delayed in the presence of ApoE4 particles.",
  "While Apoer2 quickly recycled in the presence of ApoE3, its reappearance on the cell surface was greatly delayed in the presence of ApoE4",
  "(ApoE3 -> ApoE4) -> (delayed Apoer2 recycling to the cell surface)","0.85",
  "Primary rat cortical neurons (not human, not astrocytes) treated with cell-derived, naturally secreted human ApoE3 or ApoE4 particles plus Reelin; surface biotinylation and immunoblot; 3 independent experiments. Exogenous ApoE isoform used as surrogate for genotype. Star level for the panel not resolved (legend lists *, **, ***). ARF6 not studied.",
  "Fig 2B-C","qualitative","visual_only",NA,"ambiguous_panel","3","printed_in_text","2","2 strong")
f("P2.F2","Surface levels of insulin receptor, transferrin receptor, Lrp1 and Ldlr were similar with ApoE3 or ApoE4, so the recycling defect was selective for Apoer2 rather than all receptors (no-effect finding).",
  "were not significantly affected by the presence of ApoE",
  "(ApoE3 -> ApoE4) -> (no change in surface IR, TfR, Lrp1, Ldlr)","0.7",
  "Primary rat cortical neurons with ApoE3 or ApoE4 conditioned media; surface biotinylation; 3 independent experiments. Not human, not astrocytes. Counters a general receptor-recycling defect; supports receptor-specific effect.",
  "Fig 2B-C","qualitative","visual_only",NA,"ambiguous_panel","3","printed_in_text","2","2 strong")
f("P2.F3","ApoE4 was retained longer than ApoE3 in Apoer2-containing intracellular compartments, consistent with slowed recycling of the receptor-ligand complex.",
  "The delayed recycling of Apoer2 was also apparent by the prolonged retention of cell-derived ApoE4 compared to cell-derived ApoE3 in Apoer2-containing intracellular compartments",
  "(ApoE3 -> ApoE4) -> (longer retention of ApoE with Apoer2 in endosomes)","0.55",
  "Primary rat cortical neurons incubated with ApoE-conditioned media; co-immunoprecipitation of Apoer2 and ApoE; Student's t-test. Not human, not astrocytes; surrogate for recycling.",
  "Fig 2D-E","qualitative","visual_only",NA,"ambiguous_panel","3","printed_in_text","3","3 moderate")

paper("10.1093/brain/awy289","PubMed published","30496349","P3")
f("P3.F1","Brain Rab35 protein (a recycling-endosome Rab that inactivates ARF6 and regulates multivesicular body release) was about 33% lower in 18-month-old APOE4 than APOE3 mice. This is in aged animals, outside the non-aged scope.",
  "Rab35 levels in APOE4 mice were significantly lower at 18 months of age [67.4 ± 4.7% of APOE3",
  "(APOE3 -> APOE4) -> (lower Rab35 in aged mouse brain)","0.4",
  "Whole hemibrain homogenate from humanized APOE3 and APOE4 knock-in mice at 18 months (aged); Western blot. Not astrocytes, not human, aged; Rab35 level is a surrogate for ARF6-related recycling (Rab35-ARF6 link is from the starting paper's discussion, not tested here).",
  "Fig 5D","67.4% of APOE3","printed_in_text","0.00006","printed_in_text","13-14","printed_in_text","3","5 very weak")
f("P3.F2","At 6 months of age there was no significant APOE genotype difference in brain Rab35 (or TSG101), so the Rab35 reduction appears only in older mice (does not support an early/non-aged effect).",
  "hemibrain levels of TSG101 and Rab35 showed no significant genotype-mediated differences at this age",
  "(APOE3 -> APOE4) -> (no change in Rab35 in young mouse brain)","0.4",
  "Whole hemibrain homogenate from 6-month-old humanized APOE3 and APOE4 knock-in mice; Western blot. Not astrocytes; surrogate only. Sample size read as n = 7 from the text.",
  "Fig 5D","qualitative","visual_only","0.74","printed_in_text","7","printed_in_text","3","5 very weak")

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

# self-check
valid={"printed_in_text","visual_only","estimated_from_figure","supplement_only","not_found_in_source","full_text_unavailable","ambiguous_panel"}
bad=0
for row in ws.iter_rows(min_row=3,values_only=True):
    if row[4] and '.' in str(row[4]):
        if any(v is None for v in row[4:19]): print("blank",row[4]); bad+=1
        for k in (12,14,16):
            if row[k] not in valid: print("prov",row[4],row[k]); bad+=1
        if row[17]=="1" and row[18][0] in "45": print("class1 weak",row[4]); bad+=1
        if row[17]=="4" and int(row[18][0])<3: print("class4",row[4]); bad+=1
        if row[14]=="estimated_from_figure": bad+=1
print("problems:",bad, "findings:",sum(1 for r in rows if '.' in r[4]))
