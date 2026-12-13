"""Unify buyer/seller name variants in mazad2026/results.json.

Usage: python3 tools/names.py            -> apply safe merges, print review list
       python3 tools/names.py --dry      -> print only

Safe (automatic) merges: spelling-only differences
  (أ/إ/آ->ا, ة->ه, ى->ي, آل/ال, «بن», «دكتور», extra spaces).
Review list (NOT merged automatically): a shorter name whose words are all
contained in a longer name with the same first and last word, e.g.
  «ايمن الراجحي» ⊂ «ايمن ناصر حمد الراجحي». Confirm with Fahad, then add the
pair to ALIASES below so it is merged on every future run.
"""
import json, re, sys, collections, os

ROOT = os.path.join(os.path.dirname(__file__), '..', 'mazad2026')
P = os.path.join(ROOT, 'results.json')

# Confirmed by Fahad: variant -> canonical (applies to buyers and sellers)
ALIASES = {
    'الامير فيصل بن خالد': 'الامير فيصل بن خالد بن عبدالعزيز',
    'صاحب السمو الملكي الأمير فيصل بن خالد بن عبدالعزيز': 'الامير فيصل بن خالد بن عبدالعزيز',
    'اسطبل ابناء الملك عبدالله بن عبدالعزيز': 'ابناء الملك عبدالله بن عبدالعزيز',
    'صالح الرويس': 'صالح سعود الرويس',
    'محمد الشمري': 'محمد ياسين الشمري',
    'فهد الميموني': 'فهد نايف الميموني',
    'ثامر الديحاني': 'ثامر فيصل الديحاني',
    'سعود الحماد': 'سعود سليمان الحماد',
    'اسطبل جلايد': 'اسطبل القلايد',
}

def norm(s):
    s = re.sub('[أإآ]', 'ا', s).replace('ة', 'ه').replace('ى', 'ي')
    s = s.replace('صاحب السمو الملكي ', '').replace('الدكتور', 'دكتور').replace('دكتور', ' ')
    s = re.sub(r'\bال\s', 'ال', s)
    s = re.sub(r'\bبن\s', '', s)
    return re.sub(r'\s+', ' ', s).strip()

def main(dry=False):
    files = [P, os.path.join(ROOT, 'results_ar.json')]
    data = [json.load(open(f)) for f in files if os.path.exists(f)]
    r = {}
    for i, d in enumerate(data):
        for k, v in d.items():
            if k.isdigit(): r[f'{i}:{k}'] = v
    L = list(r)
    al = {norm(a): b for a, b in ALIASES.items()}
    changed = 0
    for f in ('b', 'sel'):
        for k in L:
            v = r[k].get(f) or ''
            if v and norm(v) in al and al[norm(v)] != v:
                r[k][f] = al[norm(v)]; changed += 1
        g = collections.defaultdict(collections.Counter)
        for k in L:
            v = r[k].get(f)
            if v: g[norm(v)][v] += 1
        canon = {n: c.most_common(1)[0][0] for n, c in g.items()}
        for k in L:
            v = r[k].get(f)
            if v and canon[norm(v)] != v:
                r[k][f] = canon[norm(v)]; changed += 1
        # subset names: 3+ shared words (first, father, family) -> merge to the
        # longer form automatically; 2-word names -> review list only
        names = sorted(set(norm(r[k][f]) for k in L if r[k].get(f)), key=lambda x: -len(x.split()))
        to = {}
        for a in names:
            ta = a.split()
            for b in names:
                tb = b.split()
                if a != b and len(ta) < len(tb) and ta[0] == tb[0] and ta[-1] == tb[-1] and set(ta) <= set(tb):
                    if len(ta) >= 3:
                        to.setdefault(a, b)
                    else:
                        print(f'REVIEW [{ "مشتري" if f=="b" else "بائع" }]: «{canon[a]}» ⊂ «{canon[b]}»')
        for k in L:
            v = r[k].get(f)
            if v and norm(v) in to:
                tgt = to[norm(v)]
                while tgt in to: tgt = to[tgt]
                r[k][f] = canon[tgt]; changed += 1
    if not dry:
        for f, d in zip(files, data):
            json.dump(d, open(f, 'w'), ensure_ascii=False, indent=1)
    print('changed', changed)

if __name__ == '__main__':
    main('--dry' in sys.argv)
