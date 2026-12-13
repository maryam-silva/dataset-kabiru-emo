"""
Build train/val/test splits from Google Form responses, split BY RESPONDENT (~80/10/10).

Usage (from project root):
    python src/split_data.py --aturan self
    python src/split_data.py --aturan llm
    python src/split_data.py --aturan sepakat
    Other options: --keputusan FILE.csv, --seed 42, --outdir FOLDER

Label rules (required):
    self     final_label = respondent self-label. No LLM annotation needed.
    llm      final_label = LLM label.
    sepakat  only texts where LLM label matches self-label. Harder texts are dropped,
             so test scores tend to look better than in practice.

--keputusan: CSV with columns text_id,final_label containing manual review decisions.
Overrides the rule. Write "buang" to exclude a text.

Input : data/raw/respons_gform.xlsx, data/annotated/anotasi_gemini_v2.json
Output: data/splits/train.csv, val.csv, test.csv, ringkasan.json

Leakage prevention: all texts from one respondent stay in the same split, and exact
duplicate texts (ignoring punctuation) are used only once; conflicting labels are dropped.
Near-duplicate texts are not handled.
"""

import argparse
import csv
import json
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

import pandas as pd
from sklearn.model_selection import StratifiedGroupKFold

import trial_annotation_llm as anotasi
from trial_annotation_llm import LABELS, ROOT, load_checkpoint, load_rows

# Primary LLM: Gemini. Groq results (trial_annotation_results) are comparison only.
anotasi.JSON_PATH = anotasi.OUT_DIR / "anotasi_gemini_v2.json"

SPLITS = ["train", "val", "test"]


def make_model_text(text):
    """IndoBERT input: lowercase, strip URLs, mentions, and '#'. Emoji and punctuation are kept."""
    text = re.sub(r"https?://\S+|www\.\S+", " ", text)
    text = re.sub(r"(?<!\w)@\w+", " ", text)
    return re.sub(r"\s+", " ", text.replace("#", "")).strip().lower()


def read_decisions(path):
    with open(path, encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        if not {"text_id", "final_label"} <= set(reader.fieldnames or []):
            raise SystemExit(f"{path} must have columns text_id and final_label (comma-separated)")
        decisions = {r["text_id"].strip(): r["final_label"].strip().lower() for r in reader}
    decisions = {k: v for k, v in decisions.items() if v}
    unknown = set(decisions.values()) - set(LABELS) - {"buang"}
    if unknown:
        raise SystemExit(f"Unknown labels in {path}: {sorted(unknown)}")
    return decisions


def label_rows(rows, annotations, rule, decisions):
    """Return (labeled texts, count of dropped texts per reason)."""
    used, dropped = [], Counter()
    for row in rows:
        llm = annotations.get(row["text_id"], {}).get("label")
        if row["text_id"] in decisions:
            label = decisions[row["text_id"]]
            if label == "buang":
                dropped["dropped via manual decision"] += 1
                continue
        elif rule == "self":
            label = row["self_label"]
        elif llm is None:
            dropped["not yet annotated by LLM"] += 1
            continue
        elif rule == "llm":
            label = llm
        elif llm == row["self_label"]:
            label = llm
        else:
            dropped["LLM disagrees with self-label"] += 1
            continue
        if label not in LABELS:
            dropped["label outside schema (needs_review/other)"] += 1
            continue
        model_text = make_model_text(row["raw_text"])
        if not model_text:
            dropped["empty text after cleaning"] += 1
            continue
        used.append({"text_id": row["text_id"], "source_dataset": "gform",
                     "respondent_id": row["respondent_id"], "raw_text": row["raw_text"],
                     "model_text": model_text, "final_label": label})
    return used, dropped


def drop_duplicates(used, dropped):
    groups = defaultdict(list)
    for row in used:
        key = re.sub(r"[\W_]+", "", row["model_text"]) or row["model_text"]  # emoji-only: use as-is
        groups[key].append(row)
    unique = []
    for group in groups.values():
        if len({r["final_label"] for r in group}) > 1:
            dropped["exact duplicate with conflicting labels"] += len(group)
            continue
        unique.append(group[0])
        if len(group) > 1:
            dropped["exact duplicate removed"] += len(group) - 1
    return sorted(unique, key=lambda r: r["text_id"])


def assign_splits(df, seed):
    """10 folds per respondent with label proportion preserved: 1 test, 1 val, 8 train."""
    if df["respondent_id"].nunique() < 10:
        raise SystemExit("Need at least 10 respondents for an 80/10/10 split.")
    folds = StratifiedGroupKFold(n_splits=10, shuffle=True, random_state=seed)
    df = df.assign(split="train")
    for i, (_, index) in enumerate(folds.split(df, df["final_label"], groups=df["respondent_id"])):
        if i < 2:
            df.loc[df.index[index], "split"] = "test" if i == 0 else "val"
    assert df.groupby("respondent_id")["split"].nunique().max() == 1, "respondent appears in multiple splits"
    return df


def main():
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser(description="Build train/val/test splits per respondent")
    ap.add_argument("--aturan", choices=["self", "llm", "sepakat"], required=True)
    ap.add_argument("--keputusan", help="CSV with manual review decisions (text_id,final_label)")
    ap.add_argument("--seed", type=int, default=42)
    ap.add_argument("--outdir", default=str(ROOT / "data/splits"))
    args = ap.parse_args()

    rows = load_rows()
    annotations = load_checkpoint(rows)
    decisions = read_decisions(args.keputusan) if args.keputusan else {}
    missing = set(decisions) - {r["text_id"] for r in rows}
    if missing:
        raise SystemExit(f"text_id in decision file not found in data: {sorted(missing)[:5]}")

    used, dropped = label_rows(rows, annotations, args.aturan, decisions)
    used = drop_duplicates(used, dropped)
    if not used:
        raise SystemExit(f"No usable texts: {dict(dropped)}")
    df = assign_splits(pd.DataFrame(used), args.seed)

    counts = pd.crosstab(df["final_label"], df["split"]).reindex(index=LABELS, columns=SPLITS, fill_value=0)
    print(f"{len(rows)} texts → {len(df)} used (rule: {args.aturan})")
    for reason, n in dropped.items():
        print(f"  dropped {n:4d}: {reason}")
    print("\n" + counts.assign(total=counts.sum(axis=1)).to_string())

    warnings = [f"label '{label}' missing from {split}"
                for split in SPLITS for label in LABELS if counts.loc[label, split] == 0]
    if dropped["not yet annotated by LLM"]:
        warnings.append(f"{dropped['not yet annotated by LLM']} texts not yet LLM-annotated; split is incomplete")
    for warning in warnings:
        print(f"WARNING: {warning}")

    out = Path(args.outdir)
    out.mkdir(parents=True, exist_ok=True)
    for split in SPLITS:
        df[df["split"] == split].drop(columns="split").to_csv(out / f"{split}.csv", index=False, encoding="utf-8-sig")
    summary = {
        "rule": args.aturan, "seed": args.seed, "decision_file": args.keputusan,
        "manual_decisions": len(decisions), "source_texts": len(rows), "used_texts": len(df),
        "dropped": dict(dropped), "respondents_per_split": df.groupby("split")["respondent_id"].nunique().to_dict(),
        "labels_per_split": counts.to_dict(), "warnings": warnings,
    }
    (out / "ringkasan.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"\nSaved to {out}")


if __name__ == "__main__":
    main()
