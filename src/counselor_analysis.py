"""Counselor validation analysis: confusion matrix and disagreement lists.
    python src/analisis_validasi.py
Respondent texts are written only to data/annotated/validasi/analisis/ (local, do not publish)."""
import csv, json, warnings
warnings.filterwarnings("ignore")
import pandas as pd
from openpyxl import load_workbook
from sklearn.metrics import cohen_kappa_score as ck
from validation_sheet import KODE, OUT
from trial_annotation_llm import LABELS, ROOT

rows = list(load_workbook(OUT / "data konselor.xlsx", read_only=True).worksheets[0].iter_rows(min_row=2, values_only=True))
key = list(csv.DictReader(open(OUT / "kunci_konselor.csv", encoding="utf-8-sig")))
gem = {r["text_id"]: r for r in json.load(open(ROOT / "data/annotated/anotasi_gemini_v2.json", encoding="utf8"))}
df = pd.DataFrame([{"no": r[0], "text_id": k["text_id"], "set": k["set"], "text": r[1],
                    "counselor": KODE.get(r[2], r[2]), "counselor_2": KODE.get(r[3], r[3]) if r[3] else "",
                    "respondent": k["self_label"], "gemini": gem[k["text_id"]]["label"],
                    "gemini_uncertain": gem[k["text_id"]]["uncertain"],
                    "group": "1-209" if int(k["text_id"].split("_")[1]) <= 209 else "210-241",
                    "word_len": len(str(r[1]).split())} for r, k in zip(rows, key)])
ok = df[df.counselor.isin(LABELS)].copy()
OUTD = OUT / "analisis"
ok.to_csv(OUTD / "all_rated.csv", index=False, encoding="utf-8-sig")
ok[ok.counselor != ok.respondent].to_csv(OUTD / "counselor_vs_respondent_diff.csv", index=False, encoding="utf-8-sig")
ok[ok.counselor != ok.gemini].to_csv(OUTD / "counselor_vs_gemini_diff.csv", index=False, encoding="utf-8-sig")
ok[(ok.counselor != ok.respondent) & (ok.respondent == ok.gemini)].to_csv(OUTD / "counselor_differs_from_both.csv", index=False, encoding="utf-8-sig")
print("rated", len(ok), "| unrateable", len(df) - len(ok))
for a, b in (("counselor", "respondent"), ("counselor", "gemini")):
    print(f"\nRows = {a}, cols = {b}")
    print(pd.crosstab(ok[a], ok[b]).reindex(index=LABELS, columns=LABELS, fill_value=0).to_string())
print("\nRecall by respondent label (of texts labeled X by respondent, % counselor agrees):")
print((ok.assign(s=ok.counselor == ok.respondent).groupby("respondent").s.mean() * 100).round(0).to_string())
print("\nCounselor neutral, % per respondent label:")
print((ok.assign(n=ok.counselor == "neutral").groupby("respondent").n.mean() * 100).round(0).to_string())
print("\nBy group:")
for g, x in ok.groupby("group"):
    print(g, len(x), "coun-resp %.2f coun-gem %.2f resp-gem %.2f" % (ck(x.counselor, x.respondent), ck(x.counselor, x.gemini), ck(x.respondent, x.gemini)))
print("\nMedian word length: agreement vs disagreement")
print(ok.assign(agree=ok.counselor == ok.respondent).groupby("agree").word_len.median().to_string())
n3 = ok[(ok.counselor != ok.respondent) & (ok.respondent == ok.gemini)]
print("\nCounselor differs from respondent AND Gemini (both agree):", len(n3), "| counselor neutral among them:", (n3.counselor == "neutral").sum())
print("Counselor agrees with respondent but Gemini differs:", ((ok.counselor == ok.respondent) & (ok.gemini != ok.respondent)).sum())
print("Gemini uncertain on texts where counselor differs:", ok[ok.counselor != ok.respondent].gemini_uncertain.mean().round(2), "vs agrees", ok[ok.counselor == ok.respondent].gemini_uncertain.mean().round(2))
