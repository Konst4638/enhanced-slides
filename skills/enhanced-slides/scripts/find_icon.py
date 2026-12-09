import argparse
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
ICONS = os.path.normpath(os.path.join(HERE, "..", "assets", "icons"))


def main():
    ap = argparse.ArgumentParser(description="Search the bundled Lucide icons by name and tags (English terms)")
    ap.add_argument("terms", nargs="+")
    ap.add_argument("-n", type=int, default=12)
    a = ap.parse_args()
    with open(os.path.join(ICONS, "lucide.json"), encoding="utf8") as f:
        names = list(json.load(f).keys())
    with open(os.path.join(ICONS, "lucide-tags.json"), encoding="utf8") as f:
        tags = json.load(f)
    for term in a.terms:
        t = term.lower()
        scored = []
        for n in names:
            score = 0
            parts = n.split("-")
            if n == t:
                score += 100
            elif t in parts:
                score += 40
            elif any(x.startswith(t) for x in parts):
                score += 20
            for tag in tags.get(n, []):
                tg = tag.lower()
                if tg == t:
                    score += 15
                elif any(w.startswith(t) for w in tg.split()):
                    score += 5
            if score:
                scored.append((score - len(parts), n))
        scored.sort(reverse=True)
        hits = [n for _, n in scored[:a.n]]
        print(f"{term}: {', '.join(hits) if hits else '(nothing found, try a synonym)'}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
