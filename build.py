import openpyxl, sys
SRC=r"C:\Users\JM505 Computers\OneDrive\Desktop\CLASS WORK\KMUTT\INTELIGENT SYSTMES\EXAM\CLASS EXAM\MeeCog Challenge\submission_template.xlsx"
OUT="MecCog_H1_submission.xlsx"
wb=openpyxl.load_workbook(SRC)
ws=wb["Submission"]
H="In some types of non-Alzheimer's, non-aged human brain cells, for example astrocytes, APOE4 causes reduced endosome pH compared with APOE3."
ws["A2"]=H
NA="N/A"
rows=[]
def paper(doi,typ,pmid,pid): rows.append([None,doi,typ,pmid,pid]+[None]*14)
def f(fid,desc,quote,summ,rel,sysm,loc,eff,effp,p,pp,n,np_,cls,st):
    rows.append([None,None,None,None,fid,desc,quote,summ,rel,sysm,loc,eff,effp,p,pp,n,np_,cls,st])

paper("10.1073/pnas.1801612115","PubMed published","29946028","P1")
f("P1.F1","In astrocytes from ApoE-knockout mice with knock-in of human ApoE3 or ApoE4, endosomal pH measured with a ratiometric transferrin-FITC reporter was about 0.84 pH units lower in ApoE4 than in ApoE3.",
  "Endosomal pH in ApoE4 astrocytes was strongly reduced by ∼0.84 pH unit, relative to ApoE3",
  "(APOE3 -> APOE4) -> (lower endosomal pH, ~0.84 pH units)","0.95",
  "Cultured astrocytes from ApoE-KO mice with isogenic knock-in of human ApoE3 or ApoE4 (cited as ref 23); endosomal pH by ratiometric pH-sensitive transferrin-FITC with pH-insensitive Alexa633-transferrin. Caveat: mouse knock-in astrocytes in culture, not human brain cells; effect is in pH units, which the effect-size field does not offer, so value is in the description.",
  "Fig 3B","qualitative","visual_only","0.0037","printed_in_text","3","printed_in_text","1","1 very strong")
f("P1.F2","Endosomes of fibroblasts from an ApoE4/4 Alzheimer's patient were similarly more acidic than those of an age-matched ApoE3/3 control.",
  "A similar acidification was observed in endosomes of ApoE4/4 patient fibroblasts, compared with an ApoE3/3 control",
  "(APOE3/3 -> APOE4/4) -> (lower endosomal pH in human fibroblasts)","0.7",
  "Human skin fibroblasts, one ApoE4/4 AD patient line vs one age-matched ApoE3/3 control line; endosomal pH reporter. Caveat: fibroblasts, not brain cells; donor had AD; single donor per genotype is implied but supplement not read.",
  "Supplementary Fig S2E","qualitative","visual_only",NA,"not_found_in_source",NA,"not_found_in_source","1","3 moderate")
f("P1.F3","In ApoE4 astrocytes the absolute endosomal pH was 5.38 and the ionophore monensin (50 uM, 1 h) raised it to 5.74, which restored amyloid-beta uptake to ApoE3 levels; this indicates that the ApoE4 endosomal hyperacidity is functionally relevant.",
  "monensin treatment (50 μM for 1 h) elevated endosomal pH in ApoE4 knock-in astrocytes from 5.38 ± 0.01–5.74 ± 0.03, relative to the vehicle-treated control",
  "(monensin) -> (higher endosomal pH in APOE4 astrocytes) -> (restored Abeta clearance)","0.45",
  "ApoE4 knock-in mouse astrocytes (ApoE-KO background), 50 uM monensin vs vehicle, 1 h; ratiometric endosomal pH reporter; Abeta clearance by FACS (Fig 3F) and confocal (Fig 3G). Rescue experiment, A (APOE genotype) is not varied in this panel.",
  "Fig 3E","qualitative","visual_only","0.0005","printed_in_text","3","printed_in_text","5","4 weak")
f("P1.F4","Cytoplasmic pH did not differ between ApoE3 and ApoE4 astrocytes, so the pH change is compartment-specific rather than a global shift.",
  "Cytoplasmic pH showed no significant differences between the two ApoE isotypes",
  "(APOE3 -> APOE4) -> (no change in cytoplasmic pH)","0.4",
  "ApoE3 vs ApoE4 knock-in mouse astrocytes; cytoplasmic pH by ratiometric BCECF dye. Class 5 because the measured variable is cytoplasmic, not endosomal, pH; it is a specificity control.",
  "Fig 3D","qualitative","visual_only","0.2904","printed_in_text","3","printed_in_text","5","4 weak")
f("P1.F5","Lysosomal pH was more than 1 pH unit higher (more alkaline) in ApoE4 than ApoE3 astrocytes, the opposite direction to the endosomal change.",
  "we observed >1 pH unit elevation of lysosomal pH in ApoE4 astrocytes",
  "(APOE3 -> APOE4) -> (higher lysosomal pH; endosome-specific acidification)","0.5",
  "ApoE3 vs ApoE4 knock-in mouse astrocytes; pHrodo-green-dextran with Alexa647-dextran ratio. Different compartment from the hypothesis (lysosome, not endosome).",
  "Fig 3C","qualitative","visual_only","0.0009","printed_in_text","3","printed_in_text","5","4 weak")
f("P1.F6","NHE6, the endosomal Na+/H+ exchanger that leaks protons and so limits acidification, was about 45% lower in ApoE4 than ApoE3 astrocytes, a plausible mechanism for the lower endosomal pH.",
  "NHE6 protein was concomitantly decreased by ∼45% in ApoE4 astrocytes, compared with ApoE3",
  "(APOE3 -> APOE4) -> (less NHE6 protein -> lower endosomal pH)","0.7",
  "ApoE3 vs ApoE4 knock-in mouse astrocytes; Western blot of NHE6 monomer and dimer relative to beta-actin. NHE6 is a surrogate for endosomal pH.",
  "Fig 4C","45%","printed_in_text","0.0009","printed_in_text","4","printed_in_text","3","3 moderate")

paper("10.7554/eLife.72034","PubMed published","34617884","P2")
f("P2.F1","In mouse embryonic fibroblasts lacking NHE6 (Slc9a6 knockout) endosomal pH was significantly lower and fewer vesicles had pH of 6.4 or above than in controls, showing that NHE6 loss acidifies endosomes; APOE genotype was not varied.",
  "We found a significantly reduced number of vesicles with pH 6.4 and above in Slc9a6- fibroblasts when compared to control",
  "(NHE6 loss) -> (lower endosomal pH)","0.3",
  "Mouse embryonic fibroblasts from Slc9a6 germline-KO mice and control littermates expressing the endosomal Vamp3-pHluorin2 ratiometric reporter. Supports the NHE6 mechanism only; no APOE comparison and not brain cells.",
  "Fig 2E-F","qualitative","visual_only","<0.01","visual_only",NA,"not_found_in_source","5","5 very weak")

paper("10.1186/s13024-020-00382-8","PubMed published","32517777","P3")
f("P3.F1","Acidic-organelle (lysosome-related) pH was only 0.14 pH units higher, i.e. slightly more alkaline, in APOE4 than APOE3 astrocytes, a small difference in a compartment other than the endosome.",
  "a minimal but significant difference of 0.14 pH units between genotypes, APOE4 lysosomes being more alkaline",
  "(APOE3 -> APOE4) -> (slightly higher lysosomal pH, +0.14)","0.3",
  "Immortalized astrocytes from APOE3 and APOE4 gene-targeted-replacement mice (gift of D. Holtzman); LysoSensor Yellow/Blue fluorometry with calibration curve. Acidic organelles, not early endosomes; does not show hyperacidification.",
  "Fig 4G","qualitative","visual_only",NA,"not_found_in_source","3","printed_in_text","5","5 very weak")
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
