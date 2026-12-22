#!/usr/bin/env python3
"""
make_vectors.py
===============
Write tests/vectors.json: test cases plus the categories flock_flag.py assigns
to each. The website's classifier (web/engine/classify.js) must produce the
same answers - tests/test_parity.mjs checks it.

Cases = the hand-picked strings in tests/corpus.tsv (EFF examples, near
misses, ordinary police reasons) plus a few thousand seeded random strings
that exercise the regexes and the keyboard-mashing rules in ways nobody would
think to write by hand. The seed is fixed, so the file is reproducible.

    python tools/make_vectors.py           # rewrite tests/vectors.json
    python tools/make_vectors.py --check   # exit 1 if it is stale (CI)
"""

import argparse
import importlib.util
import json
import os
import random
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CORPUS = os.path.join(ROOT, "tests", "corpus.tsv")
OUT = os.path.join(ROOT, "tests", "vectors.json")

KEY_ROWS = ["qwertyuiop", "asdfghjkl", "zxcvbnm"]
WORDS = (
    "because just i said so want to tbd idk lol lmao haha hehe blah n/a none unknown pending "
    "protest protests no kings riot riots rally picket sit-in demonstration roma gypsy g*psy "
    "irish traveler traveller crew scam residency rv employment background check music loud "
    "noise exhaust weird sexy idiot ice hsi ero cbp dhs immigration deportation custody civil "
    "matter abortion mosque journalist transgender bounty my car dob ssn buy walk interdiction "
    "stolen vehicle burglary theft warrant suspect case investigation property liberty strewn "
    "million opinion honolulu investigatafy asdf hjkl lkjh xxxx 24-0001 B/M W/F"
).split()


def load_flock_flag():
    spec = importlib.util.spec_from_file_location("flock_flag", os.path.join(ROOT, "flock_flag.py"))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def corpus_cases():
    cases = []
    with open(CORPUS, encoding="utf-8") as f:
        for line in f:
            if line.startswith("#") or not line.strip("\n"):
                continue
            parts = line.rstrip("\n").split("\t") + ["", ""]
            cases.append(parts[:3])
    return cases


def random_cases(n=3000, seed=20261222):
    rng = random.Random(seed)
    letters = "abcdefghijklmnopqrstuvwxyz"
    seps = [" ", "  ", ", ", ". ", " - ", "/", "", "!", "?", "+", ":"]
    cases = []
    for i in range(n):
        kind = i % 6
        if kind == 0:  # keyboard-row fragments, mixed case
            row = rng.choice(KEY_ROWS)
            start = rng.randrange(len(row))
            frag = "".join(row[(start + rng.choice([-1, 0, 1, 1, 2])) % len(row)] for _ in range(rng.randint(3, 12)))
            s = frag
        elif kind == 1:  # random letters
            s = "".join(rng.choice(letters) for _ in range(rng.randint(1, 14)))
        elif kind == 2:  # word salad from the vocabulary above
            s = rng.choice(seps).join(rng.choice(WORDS) for _ in range(rng.randint(1, 5)))
        elif kind == 3:  # right-hand only letters
            s = "".join(rng.choice("hjkluiopnmy") for _ in range(rng.randint(4, 10)))
        elif kind == 4:  # single tokens with punctuation around them
            s = rng.choice(["", " ", ".", "*", "?", "-", "("]) + rng.choice(WORDS) + rng.choice(["", ".", "!", "+", " lol", "?"])
        else:  # repeated letters and digits
            ch = rng.choice(letters + "0123456789")
            s = ch * rng.randint(1, 8) + rng.choice(["", " " + rng.choice(WORDS)])
        if rng.random() < 0.3:
            s = s.upper()
        elif rng.random() < 0.2:
            s = s.title()
        case = rng.choice(["", "", "", "LOL", "TBD", rng.choice(WORDS)])
        cases.append([s, case, ""])
    return cases


def build(ff):
    vectors = []
    for reason, case, mod in corpus_cases() + random_cases():
        cats = ff.categorize(reason, mod or None, case or None)
        vectors.append({"reason": reason, "case": case, "moderation": mod, "expect": cats})
    return json.dumps(vectors, ensure_ascii=False, indent=0) + "\n"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--check", action="store_true")
    args = ap.parse_args()
    text = build(load_flock_flag())
    if args.check:
        current = open(OUT, encoding="utf-8").read() if os.path.exists(OUT) else ""
        if current != text:
            sys.exit("tests/vectors.json is out of date: run python tools/make_vectors.py")
        print("vectors.json is up to date")
        return
    with open(OUT, "w", encoding="utf-8") as f:
        f.write(text)
    cases = text.count('"expect"')
    print(f"wrote {os.path.relpath(OUT, ROOT)} ({cases} cases)")


if __name__ == "__main__":
    main()
