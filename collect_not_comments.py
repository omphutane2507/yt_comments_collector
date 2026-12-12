"""
NOT (Non-Hate / Non-Offensive) MARATHI COMMENT COLLECTOR
=======================================================

Collects 30,000 unique, non-offensive ('NOT') YouTube comments from the
exact same discovery queries used for toxic comment collection, ensuring
domain parity without topic bias.

A comment is kept as 'NOT' only if:
  1. It has ZERO matches against the offensive lexicon (HATE / OFFN / PRFN).
  2. It is not already present in output/comments_by_category.csv.
  3. It passes basic quality checks (contains Devanagari or Latin letters,
     not pure spam/URLs/single-word noise).

Output:
  output/comments_not_30k.csv
"""

import os
import re
from collections import defaultdict

import pandas as pd

import collect_by_category as cbc

TARGET_NOT_COUNT = 30000
MAX_NOT_PER_VIDEO = 150
MAX_NOT_PER_QUERY = 1200

_URL_RE = re.compile(r"https?://\S+|www\.\S+", re.IGNORECASE)
_LETTER_RE = re.compile(r"[a-zA-Z\u0900-\u097F]")


def is_quality_not_comment(text):
    """Return True if the comment is meaningful text (not pure URL/emoji/noise)."""
    if not isinstance(text, str):
        return False
    cleaned = _URL_RE.sub("", text).strip()
    if len(cleaned) < 10 and len(cleaned.split()) < 2:
        return False
    if not _LETTER_RE.search(cleaned):
        return False
    return True


def main():
    print("=" * 70)
    print("MARATHI 'NOT' (NON-OFFENSIVE) COMMENT COLLECTOR")
    print("=" * 70)

    cbc._validate_api_key()

    print(f"\nLoading lexicon from: {os.path.basename(cbc.LEXICON_EXCEL)}")
    lexicon = cbc.load_lexicon(cbc.LEXICON_EXCEL, cbc.LEXICON_SHEET)
    print(f"Lexicon loaded: {len(lexicon)} offensive terms (used for inverse filtering)")

    existing_toxic_path = os.path.join(cbc.OUTPUT_DIR, "comments_by_category.csv")
    not_output_path = os.path.join(cbc.OUTPUT_DIR, "comments_not_30k.csv")

    seen_hashes = set()

    if os.path.exists(existing_toxic_path):
        toxic_df = pd.read_csv(existing_toxic_path, encoding="utf-8-sig")
        for t in toxic_df["comment_text"].dropna():
            seen_hashes.add(cbc._comment_hash(str(t)))
        print(f"Preloaded {len(seen_hashes)} existing toxic comment hashes for deduplication.")

    not_rows = []
    if os.path.exists(not_output_path):
        prev_not_df = pd.read_csv(not_output_path, encoding="utf-8-sig")
        for _, r in prev_not_df.iterrows():
            t = str(r["comment_text"]) if pd.notna(r["comment_text"]) else ""
            if t.strip():
                h = cbc._comment_hash(t)
                if h not in seen_hashes:
                    seen_hashes.add(h)
                    not_rows.append({"comment_text": t, "category": "NOT"})
        print(f"Resuming from {len(not_rows)} previously collected NOT comments.")

    if len(not_rows) >= TARGET_NOT_COUNT:
        print(f"\n[TARGET REACHED] Already have {len(not_rows)} NOT comments.")
        cbc.safe_to_csv(pd.DataFrame(not_rows[:TARGET_NOT_COUNT]), not_output_path)
        return

    channel_video_count = defaultdict(int)
    seen_videos = set()
    stop_reason = "Completed all queries"

    def flush():
        if not_rows:
            cbc.safe_to_csv(pd.DataFrame(not_rows), not_output_path)

    try:
        for query in cbc.DISCOVERY_QUERIES:
            if len(not_rows) >= TARGET_NOT_COUNT:
                stop_reason = f"Target ({TARGET_NOT_COUNT}) reached"
                break

            print()
            print("=" * 70)
            print(f"QUERY: {query}  |  NOT collected: {len(not_rows)}/{TARGET_NOT_COUNT}")
            print("=" * 70)

            videos = cbc.search_videos(query)
            print(f"Videos found: {len(videos)}")
            query_count = 0

            for video in videos:
                if len(not_rows) >= TARGET_NOT_COUNT or query_count >= MAX_NOT_PER_QUERY:
                    break

                vid_id = video["id"].get("videoId")
                if not vid_id or vid_id in seen_videos:
                    continue
                seen_videos.add(vid_id)

                snippet = video["snippet"]
                channel_id = snippet.get("channelId", "")
                channel_title = snippet.get("channelTitle", "")
                video_title = snippet.get("title", "")

                if channel_video_count[channel_id] >= cbc.MAX_VIDEOS_PER_CHANNEL:
                    continue
                channel_video_count[channel_id] += 1

                print(f"  Video: {video_title[:65]} ({channel_title})")
                comments = cbc.get_comments(vid_id)

                vid_added = 0
                for comment in comments:
                    if (
                        len(not_rows) >= TARGET_NOT_COUNT
                        or query_count >= MAX_NOT_PER_QUERY
                        or vid_added >= MAX_NOT_PER_VIDEO
                    ):
                        break

                    text = comment["comment_text"]
                    if not is_quality_not_comment(text):
                        continue

                    h = cbc._comment_hash(text)
                    if h in seen_hashes:
                        continue

                    # Keep ONLY if zero offensive lexicon matches
                    if cbc.find_matches(text, lexicon):
                        continue

                    seen_hashes.add(h)
                    not_rows.append({"comment_text": text, "category": "NOT"})
                    vid_added += 1
                    query_count += 1

                if vid_added > 0:
                    flush()
                print(f"    -> Added {vid_added} NOT comments | Total: {len(not_rows)}/{TARGET_NOT_COUNT}")

    except cbc.QuotaExceededError as qe:
        stop_reason = f"Quota exhausted ({qe})"
        print(f"\n[QUOTA EXHAUSTED] {qe}")
    except KeyboardInterrupt:
        stop_reason = "Interrupted by user"
        print("\n[INTERRUPTED] Saving collected NOT comments...")
    finally:
        flush()
        print()
        print("=" * 70)
        print("NOT COLLECTION SUMMARY")
        print("=" * 70)
        print(f"Status        : {stop_reason}")
        print(f"Total NOT     : {len(not_rows)}")
        print(f"Saved to      : {not_output_path}")
        print("=" * 70)


if __name__ == "__main__":
    main()
