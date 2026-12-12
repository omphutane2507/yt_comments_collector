"""
label_with_lexicon.py

Weak-label comments with Cleaned_Lexicon_Marathi_English.xlsx using WHOLE-TOKEN matching.
Output labels are CANDIDATES for human review, not ground truth.

Usage:
    pip install pandas openpyxl
    python label_with_lexicon.py --lexicon Cleaned_Lexicon_Marathi_English.xlsx \
        --input comments.csv --text_col comment_text --output labeled.csv
"""
import argparse
import re
import unicodedata

import pandas as pd

ZERO_WIDTH = dict.fromkeys(map(ord, '\u200b\u200c\u200d\ufeff'), None)
URL = re.compile(r'https?://\S+|www\.\S+')
MENTION = re.compile(r'@\S*')
TOKEN = re.compile(r'[A-Za-z]+|[\u0900-\u097F]+')
REPEAT = re.compile(r'([A-Za-z])\1{2,}')


def normalize(text):
    t = unicodedata.normalize('NFC', str(text)).translate(ZERO_WIDTH)
    t = MENTION.sub(' ', URL.sub(' ', t))
    t = t.replace('\u0901', '\u0902').replace('\u093c', '').lower()
    return REPEAT.sub(r'\1\1', t)  # chutiyaaaa -> chutiyaa


def tokens_of(text):
    return TOKEN.findall(normalize(text))


def load_lexicon(path):
    lex = pd.read_excel(path, sheet_name='Lexicon').fillna('')
    ctx = pd.read_excel(path, sheet_name='Context_Terms').fillna('')
    entries = {}
    for r in lex.itertuples():
        entries[tuple(tokens_of(r.term))] = (r.category, r.term, r.needs_context)
    context = {t for term in ctx['term'] for t in tokens_of(term)}
    return entries, context, max(len(k) for k in entries)


def label_comment(text, entries, context, max_n):
    toks = tokens_of(text)
    hits = {}
    for n in range(1, max_n + 1):
        for i in range(len(toks) - n + 1):
            e = entries.get(tuple(toks[i:i + n]))
            if e:
                hits.setdefault(e[0], []).append((e[1], e[2]))
    prfn, offn = hits.get('PRFN', []), hits.get('OFFN', [])
    threat, excl = hits.get('THREAT', []), hits.get('EXCLUSION', [])
    ident = hits.get('IDENTITY', []) + hits.get('IDENTITY_LINKED', [])
    ctx_hits = sorted({t for t in toks if t in context})

    if ident and (prfn or offn or threat or excl):
        label = 'HATE_candidate'      # identity + abuse; a lexicon cannot decide HATE alone
    elif prfn:
        label = 'PRFN'
    elif offn or threat:
        label = 'OFFN'
    else:
        label = 'NOT'
    scored = prfn + offn + threat
    confident = any(nc == 'N' for _, nc in scored)
    needs_review = (label == 'HATE_candidate' or bool(ctx_hits) or bool(threat) or bool(excl)
                    or (label in ('PRFN', 'OFFN') and not confident))
    matched = [f'{c}:{t}' for c, items in hits.items() for t, _ in items]
    return pd.Series({
        'candidate_label': label,
        'binary_label': 'NOT' if label == 'NOT' else 'HOF',
        'confidence': 'high' if confident else ('low' if scored else 'none'),
        'needs_review': needs_review,
        'matched_terms': '; '.join(matched),
        'context_terms': '; '.join(ctx_hits),
    })


if __name__ == '__main__':
    ap = argparse.ArgumentParser()
    ap.add_argument('--lexicon', required=True)
    ap.add_argument('--input', required=True)
    ap.add_argument('--text_col', default='comment_text')
    ap.add_argument('--output', default='labeled.csv')
    a = ap.parse_args()
    entries, context, max_n = load_lexicon(a.lexicon)
    df = pd.read_csv(a.input, encoding='utf-8-sig')
    out = df[a.text_col].apply(lambda t: label_comment(t, entries, context, max_n))
    df = df.drop(columns=[c for c in out.columns if c in df.columns])
    pd.concat([df, out], axis=1).to_csv(a.output, index=False, encoding='utf-8-sig')
    print(out['candidate_label'].value_counts().to_string())
    print('needs_review:', int(out['needs_review'].sum()), 'of', len(out))
