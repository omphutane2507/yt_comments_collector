"""
CLEAN WHOLE-TOKEN HOF COMMENT COLLECTOR
=======================================

Collects genuine Romanized / code-mixed HOF comments (HATE_candidate, OFFN, PRFN)
using WHOLE-TOKEN matching from Cleaned_Lexicon_Marathi_English.xlsx and
label_with_lexicon.py.

Filters applied to match marathi_hate_speech_clean.csv:
  1. Strips @mentions and normalizes whitespace.
  2. Excludes Devanagari-only comments (requires at least one Latin letter [A-Za-z]).
  3. Deduplicates against output/marathi_hate_speech_clean.csv and prior batches.
  4. Keeps only comments where label_comment()['binary_label'] == 'HOF'.

Output:
  output/comments_hof_clean_new.csv
"""

import os
import re
from collections import defaultdict

import pandas as pd

import collect_by_category as cbc
import label_with_lexicon as lwl

LEXICON_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Cleaned_Lexicon_Marathi_English.xlsx")
CLEAN_BASE_PATH = os.path.join(cbc.OUTPUT_DIR, "marathi_hate_speech_clean.csv")
NEW_HOF_PATH = os.path.join(cbc.OUTPUT_DIR, "comments_hof_clean_batch2.csv")
SEEN_QUERIES_PATH = os.path.join(cbc.OUTPUT_DIR, "hof_seen_queries.txt")

TARGET_TOTAL_HOF = 15000
MAX_HOF_PER_VIDEO = 500
# Fetch deeper into active comment sections (1 unit/100 comments vs 100 units/search)
cbc.MAX_COMMENTS_PER_VIDEO = 1500

_MENTION_RE = re.compile(r"@[\w.\-]+")
_LATIN_RE = re.compile(r"[A-Za-z]")


def clean_text(text):
    if not isinstance(text, str):
        return ""
    text = _MENTION_RE.sub("", text)
    return re.sub(r"\s+", " ", text).strip()


def main():
    print("=" * 70)
    print("CLEAN WHOLE-TOKEN HOF COLLECTOR (OPTION 1)")
    print("=" * 70)

    cbc._validate_api_key()

    entries, context, max_n = lwl.load_lexicon(LEXICON_PATH)
    print(f"Loaded cleaned lexicon ({len(entries)} entries, max_n={max_n}).")

    seen_keys = set()
    existing_hof_count = 0

    if os.path.exists(CLEAN_BASE_PATH):
        base_df = pd.read_csv(CLEAN_BASE_PATH, encoding="utf-8-sig")
        for _, r in base_df.iterrows():
            t = str(r["comment_text"]) if pd.notna(r["comment_text"]) else ""
            if t:
                seen_keys.add(t.lower())
        existing_hof_count = int((base_df["binary_label"] == "HOF").sum())
        print(f"Preloaded {len(seen_keys)} existing comments ({existing_hof_count} existing HOF).")

    new_rows = []
    if os.path.exists(NEW_HOF_PATH):
        prev_df = pd.read_csv(NEW_HOF_PATH, encoding="utf-8-sig")
        for _, r in prev_df.iterrows():
            t = str(r["comment_text"]) if pd.notna(r["comment_text"]) else ""
            if t and t.lower() not in seen_keys:
                seen_keys.add(t.lower())
                new_rows.append(r.to_dict())
        print(f"Resuming with {len(new_rows)} previously collected new HOF comments.")

    total_hof = existing_hof_count + len(new_rows)
    print(f"Current total HOF: {total_hof}/{TARGET_TOTAL_HOF}\n")

    if total_hof >= TARGET_TOTAL_HOF:
        print("Target HOF count already reached!")
        return

    channel_video_count = defaultdict(int)
    seen_videos = set()
    stop_reason = "Completed all queries"

    extra_queries = [
        "Marathi roast",
        "Marathi meme reaction",
        "Marathi standup comedy",
        "Marathi gaming live",
        "Maharashtra politics debate",
        "Marathi troll video",
        "Marathi rap diss",
        "Pune traffic fight",
        "Mumbai local fight",
        "Marathi YouTuber controversy",
        "Marathi serial troll",
        "IPL Mumbai Indians Marathi",
        "Rohit Sharma Marathi",
        "Chhava movie Marathi review",
        "Marathi podcast controversy",
        "Maharashtra news debate live",
        "Gautami Patil controversy",
        "Rakhi Sawant Marathi",
        "Nikki Tamboli Bigg Boss Marathi",
        "Suraj Chavan Bigg Boss Marathi",
    ]
    all_queries = list(dict.fromkeys(cbc.DISCOVERY_QUERIES + extra_queries))

    seen_queries = set()
    if os.path.exists(SEEN_QUERIES_PATH):
        with open(SEEN_QUERIES_PATH, "r", encoding="utf-8") as f:
            seen_queries = {line.strip() for line in f if line.strip()}
    elif "Marathi actress interview" in all_queries:
        # Skip queries already searched in yesterday's run
        idx = all_queries.index("Marathi actress interview")
        seen_queries = set(all_queries[:idx])
        with open(SEEN_QUERIES_PATH, "w", encoding="utf-8") as f:
            for q in all_queries[:idx]:
                f.write(q + "\n")
        print(f"Skipping {len(seen_queries)} queries already searched yesterday.")

    def flush():
        if new_rows:
            cbc.safe_to_csv(pd.DataFrame(new_rows), NEW_HOF_PATH)

    try:
        for query in all_queries:
            if query in seen_queries:
                continue
            if total_hof >= TARGET_TOTAL_HOF:
                stop_reason = f"Target ({TARGET_TOTAL_HOF} total HOF) reached"
                break

            print()
            print("=" * 70)
            print(f"QUERY: {query}  |  Total HOF: {total_hof}/{TARGET_TOTAL_HOF}")
            print("=" * 70)

            videos = cbc.search_videos(query)
            print(f"Videos found: {len(videos)}")

            for video in videos:
                if total_hof >= TARGET_TOTAL_HOF:
                    stop_reason = f"Target ({TARGET_TOTAL_HOF} total HOF) reached"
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

                comments = cbc.get_comments(vid_id)
                vid_added = 0

                for comment in comments:
                    if total_hof >= TARGET_TOTAL_HOF or vid_added >= MAX_HOF_PER_VIDEO:
                        break

                    text = clean_text(comment["comment_text"])
                    if not text or not _LATIN_RE.search(text):
                        continue

                    key = text.lower()
                    if key in seen_keys:
                        continue

                    res = lwl.label_comment(text, entries, context, max_n)
                    if res["binary_label"] != "HOF":
                        continue

                    seen_keys.add(key)
                    new_rows.append(
                        {
                            "comment_text": text,
                            "candidate_label": res["candidate_label"],
                            "binary_label": res["binary_label"],
                            "confidence": res["confidence"],
                            "needs_review": res["needs_review"],
                            "matched_terms": res["matched_terms"],
                            "context_terms": res["context_terms"],
                        }
                    )
                    vid_added += 1
                    total_hof += 1

                if vid_added > 0:
                    flush()
                    print(f"  {video_title[:55]} ({channel_title}) -> +{vid_added} HOF | Total HOF: {total_hof}/{TARGET_TOTAL_HOF}")

            if total_hof < TARGET_TOTAL_HOF:
                seen_queries.add(query)
                with open(SEEN_QUERIES_PATH, "a", encoding="utf-8") as f:
                    f.write(query + "\n")

    except cbc.QuotaExceededError as qe:
        stop_reason = f"Quota exhausted ({qe})"
        print(f"\n[QUOTA EXHAUSTED] {qe}")
    except KeyboardInterrupt:
        stop_reason = "Interrupted by user"
        print("\n[INTERRUPTED] Saving collected HOF comments...")
    finally:
        flush()
        print()
        print("=" * 70)
        print("CLEAN HOF COLLECTION SUMMARY")
        print("=" * 70)
        print(f"Status        : {stop_reason}")
        print(f"New HOF added : {len(new_rows)}")
        print(f"Total HOF now : {total_hof}")
        print(f"Saved to      : {NEW_HOF_PATH}")
        if new_rows:
            counts = pd.DataFrame(new_rows)["candidate_label"].value_counts().to_dict()
            print("New HOF breakdown:", counts)
        print("=" * 70)


if __name__ == "__main__":
    main()
