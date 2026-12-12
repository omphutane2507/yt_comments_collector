"""
DATASET PREPARATION, ANONYMIZATION & STRATIFIED SPLITTING
=========================================================

Combines:
  - output/comments_by_category.csv (30,000 toxic: HATE, OFFN, PRFN)
  - output/comments_not_30k.csv     (30,000 neutral: NOT)

Steps performed:
  1. Anonymizes @mentions -> @USER and normalizes whitespace/Unicode (NFKC).
  2. Deduplicates across all classes (preserving toxic labels if any collision).
  3. Adds 'binary_label' column ('HOF' vs 'NOT') alongside 'category'.
  4. Saves unified dataset to output/marathi_hate_speech_60k.csv.
  5. Creates stratified 80/10/10 splits in output/splits/ (train.csv, val.csv, test.csv).
  6. Exports a 1,000-row stratified audit sample for human verification.
"""

import os
import re
import unicodedata

import pandas as pd
from sklearn.model_selection import train_test_split

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(SCRIPT_DIR, "output")
SPLITS_DIR = os.path.join(OUTPUT_DIR, "splits")

TOXIC_PATH = os.path.join(OUTPUT_DIR, "comments_by_category.csv")
NOT_PATH = os.path.join(OUTPUT_DIR, "comments_not_30k.csv")
COMBINED_PATH = os.path.join(OUTPUT_DIR, "marathi_hate_speech_60k.csv")
AUDIT_PATH = os.path.join(OUTPUT_DIR, "audit_sample_for_human_review.csv")

_MENTION_RE = re.compile(r"@[\w.\-]+")


def clean_and_anonymize(text):
    """Normalize Unicode, strip @mentions for privacy, and collapse whitespace."""
    if not isinstance(text, str):
        return ""
    text = unicodedata.normalize("NFKC", text)
    text = re.sub(r"[\u200b-\u200f\ufeff]", "", text)
    text = _MENTION_RE.sub("", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def main():
    if not os.path.exists(TOXIC_PATH):
        raise FileNotFoundError(f"Missing toxic dataset: {TOXIC_PATH}")
    if not os.path.exists(NOT_PATH):
        raise FileNotFoundError(f"Missing NOT dataset: {NOT_PATH}")

    os.makedirs(SPLITS_DIR, exist_ok=True)

    print("Loading datasets...")
    toxic_df = pd.read_csv(TOXIC_PATH, encoding="utf-8-sig")
    not_df = pd.read_csv(NOT_PATH, encoding="utf-8-sig")

    print(f"  Toxic rows loaded : {len(toxic_df)}")
    print(f"  NOT rows loaded   : {len(not_df)}")

    # Combine with toxic first so any post-anonymization duplicate keeps toxic label
    df = pd.concat([toxic_df, not_df], ignore_index=True)
    df["comment_text"] = df["comment_text"].apply(clean_and_anonymize)
    df = df[df["comment_text"].str.len() > 0].copy()

    # Deduplicate on normalized lowercase text
    df["_dedup_key"] = df["comment_text"].str.lower()
    before_dedup = len(df)
    df = df.drop_duplicates(subset=["_dedup_key"], keep="first").drop(columns=["_dedup_key"])
    df = df.reset_index(drop=True)
    print(f"  Deduplicated      : {before_dedup} -> {len(df)} unique comments")

    # Add binary label (HOF = Hate or Offensive, NOT = Non-Offensive)
    df["binary_label"] = df["category"].apply(
        lambda c: "NOT" if c == "NOT" else "HOF"
    )

    # Shuffle deterministically before saving & splitting
    df = df.sample(frac=1.0, random_state=42).reset_index(drop=True)

    df.to_csv(COMBINED_PATH, index=False, encoding="utf-8-sig")
    print(f"\nSaved combined dataset: {COMBINED_PATH} ({len(df)} rows)")

    # Stratified 80 / 10 / 10 split by fine-grained category
    train_df, temp_df = train_test_split(
        df,
        test_size=0.20,
        random_state=42,
        stratify=df["category"],
    )
    val_df, test_df = train_test_split(
        temp_df,
        test_size=0.50,
        random_state=42,
        stratify=temp_df["category"],
    )

    train_path = os.path.join(SPLITS_DIR, "train.csv")
    val_path = os.path.join(SPLITS_DIR, "val.csv")
    test_path = os.path.join(SPLITS_DIR, "test.csv")

    train_df.to_csv(train_path, index=False, encoding="utf-8-sig")
    val_df.to_csv(val_path, index=False, encoding="utf-8-sig")
    test_df.to_csv(test_path, index=False, encoding="utf-8-sig")

    # Export 1,000-row stratified audit sample (250 per category) for human review
    audit_parts = []
    for cat in ["HATE", "OFFN", "PRFN", "NOT"]:
        sub = df[df["category"] == cat]
        n = min(250, len(sub))
        audit_parts.append(sub.sample(n=n, random_state=42))
    audit_df = pd.concat(audit_parts, ignore_index=True).sample(frac=1.0, random_state=42)
    audit_df["human_verified_category"] = ""
    audit_df.to_csv(AUDIT_PATH, index=False, encoding="utf-8-sig")

    print("\n" + "=" * 70)
    print("DATASET PREPARATION COMPLETE")
    print("=" * 70)
    print(f"Total unique comments : {len(df)}")
    print("\nMulti-class distribution:")
    print(df["category"].value_counts().to_string())
    print("\nBinary distribution:")
    print(df["binary_label"].value_counts().to_string())
    print("\nStratified splits saved:")
    print(f"  train.csv : {len(train_df):5d} rows -> {train_path}")
    print(f"  val.csv   : {len(val_df):5d} rows -> {val_path}")
    print(f"  test.csv  : {len(test_df):5d} rows -> {test_path}")
    print(f"  audit     : {len(audit_df):5d} rows -> {AUDIT_PATH}")
    print("=" * 70)


if __name__ == "__main__":
    main()
