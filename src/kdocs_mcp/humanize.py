"""Humanize lint: find the wording that makes a report read as AI-written, before it is built.

The patterns follow the Humanizer skill by Siqi Chen (https://github.com/blader/humanizer, MIT licence),
cut down to what applies to a lab report and what a pattern match can find reliably. Structural tells
(not-X-but-Y contrasts, staged openers, one-line closers, dashes, decorative bold) come first because a
careful writer almost never uses them by accident; word-level tells are weaker and only count when several
show up together.

This module only finds the tells. The rewrite is done by the AI with HUMANIZER_GUIDE, so facts, numbers and
citations stay exactly as they were.
"""

from __future__ import annotations

import re
from collections import Counter

HUMANIZER_GUIDE = """\
# Humanize pass for a lab report (after the Humanizer skill, github.com/blader/humanizer, MIT)

Run this over the prose of the whole report as the LAST writing step, then run humanize_check again.
Change prose only. Keep every number, unit, table, equation, figure/table label, @fig/@tbl reference,
[@citation], heading and the section order exactly as they are.

Voice: a plain, neutral lab report in the past tense ("The site was opened in...", "SAM predicted 7,062 kWh").
Passive voice is normal here. Write what was done and seen, first-hand. No sales tone, no drama.

Fix on one sighting (strong tells):
1. Not X but Y / "not only... but also" / "rather than" contrasts that answer nobody. State the point.
2. One-line closers that repeat the paragraph ("This shows the importance of...", "Overall, ..."). Cut them.
3. Sayings that sound deep ("at its core", "in reality", "the heart of the matter"). Say the specific thing.
4. Staged run-ups ("Let's look at", "Here's the thing", "It is worth noting that"). Start with the point.
5. Arguing with no one ("To be clear", "This is not to say", "One might think"). Remove it.
6. Dashes: no em dashes (—), en dashes (–) or " -- " in prose. Use a full stop, comma, colon or brackets.
   Write ranges in words: "2 to 3 m/s", not "2–3 m/s".
7. Bold as decoration: bold only the discussion questions. No bold labels inside paragraphs or lists.
8. Chatbot residue ("I hope this helps", "Certainly", "let me know") and knowledge-limit disclaimers.
9. Writing about the document ("the table below shows", "this section covers", "the screenshot shows",
   "the notes say"). Describe the subject: "The south-west sector is the largest (@fig:rose)."

Fix when several appear together (weaker tells):
- Stock AI words: crucial, pivotal, robust (figurative), delve, enhance, highlight (verb), showcase,
  underscore, leverage, utilise, seamless, intricate, landscape, testament, valuable, key (adjective).
- Inflated significance ("plays a vital role", "a significant impact", "setting the stage").
- Shallow -ing tails (", highlighting the...", ", ensuring that...", ", reflecting...").
- "serves as / stands as / functions as" in place of "is".
- Stacked hedges ("could potentially", "may possibly"). One honest "about" or "likely" is fine.
- Forced triads: three items only when there really are three.
- "Furthermore / Moreover / Additionally" at the start of sentence after sentence.

Then check: every fact, number, date and citation is still there and unchanged; sentence lengths vary;
it reads like a student who did the practical wrote it.
"""

# (rule id, strength, pattern, advice). strength: "fix" = act on one sighting, "review" = weak alone.
_RULES: list[tuple[str, str, str, str]] = [
    ("not-x-but-y", "fix", r"\bnot (?:just|only|merely|simply) [^.;:\n]{1,60}?,?\s+but (?:also |rather )?\w",
     "Contrast against something nobody claimed. State the point directly."),
    ("not-x-but-y", "fix", r"\bnot (?:a|an|the) \w+(?: \w+)?,? but (?:a|an|the|rather)\b",
     "Not-X-but-Y contrast. State the point directly."),
    ("not-x-but-y", "fix", r"\b(?:it|this|that)(?:'s| is| was) not (?:about )?[^.;\n]{1,50}[,;] (?:it|this|that)(?:'s| is| was)\b",
     "'It's not X, it's Y'. State Y directly."),
    ("not-x-but-y", "fix", r"\bThis does not mean\b[^.]*\.\s+It means\b",
     "Split contrast ('This does not mean X. It means Y.'). State Y."),
    ("closer", "fix", r"(?:^|(?<=[.!?]\s))(?:Overall|Ultimately|In summary|In essence),",
     "Closing verdict that repeats the paragraph. Cut it or give the new fact."),
    ("closer", "fix", r"\b(?:this|which) (?:shows|highlights|underscores|demonstrates) the (?:importance|significance|value) of\b",
     "Closer that names the lesson. Cut it or say the specific consequence."),
    ("saying", "fix", r"\b(?:at its core|in reality|what really matters|the heart of the matter|the real question is|fundamentally,)",
     "Saying that sounds deep. Replace with the specific claim."),
    ("run-up", "fix", r"\b(?:let'?s (?:dive|explore|break|look|take a look)|here'?s (?:the thing|what)|without further ado|"
     r"it is (?:important|worth|crucial|interesting) to (?:note|mention|highlight)|it should be noted that|"
     r"it is worth noting|needless to say)\b",
     "Staged run-up before the point. Start with the point."),
    ("no-one", "fix", r"\b(?:to be clear|this is not to say|don'?t get me wrong|one might (?:be tempted|think|argue)|"
     r"it would be easy to)\b", "Arguing with no one. Remove it, or state the real claim."),
    ("chatbot", "fix", r"\b(?:i hope this helps|certainly!|of course!|great question|let me know|feel free to|"
     r"as an ai|as of my (?:last|latest)|based on (?:the )?available information|while specific details are limited)\b",
     "Chatbot residue. Remove it."),
    ("about-the-document", "fix", r"\b(?:the (?:table|figure|section|chart) below (?:shows|compares|lists|summari[sz]es)|"
     r"this section (?:covers|describes|presents|is organi[sz]ed)|(?:the|my|our) notes (?:say|says|show|state)|"
     r"the screenshot (?:shows|confirms|indicates)|compiled from|generated from|flagged rather than guessed)\b",
     "Writes about the document or the sources instead of the subject. Describe the subject and cite the figure/table."),
    ("ai-word", "review", r"\b(?:crucial|pivotal|paramount|delv(?:e|es|ed|ing)|seamless(?:ly)?|leverag(?:e|es|ed|ing)|"
     r"utili[sz](?:e|es|ed|ing|ation)|harness(?:es|ed|ing)?|foster(?:s|ed|ing)?|intricate|intricacies|multifaceted|holistic|"
     r"underscor(?:e|es|ed|ing)|showcas(?:e|es|ed|ing)|tapestry|testament|realm|enhanc(?:e|es|ed|ing|ement)|"
     r"meticulous(?:ly)?|garner(?:s|ed)?|bolster(?:s|ed)?|vibrant|interplay|invaluable|commendable|notably)\b",
     "Stock AI word. Use the plain word (important, use, show, improve...) or cut it."),
    ("ai-word", "review", r"\bhighlight(?:s|ed|ing)?\b(?! (?:colour|color))", "'highlight' as a verb. Say 'show' or cut."),
    ("ai-word", "review", r"\brobust(?:ly|ness)?\b", "'robust' (figurative). Say what makes it strong, or cut."),
    ("ai-word", "review", r"\b(?:landscape|key)\b(?= (?:role|factor|aspect|insight|takeaway|consideration|component))",
     "'key X' / 'landscape'. Say which one and why, or cut."),
    ("inflation", "review", r"\b(?:plays? an? (?:vital|crucial|key|pivotal|important|significant) role|a significant impact|"
     r"setting the stage|evolving landscape|stands as|a step in the right direction|paves? the way)\b",
     "Inflated significance. State the plain effect with a number if you have one."),
    ("ing-tail", "review", r",\s+(?:highlighting|underscoring|emphasi[sz]ing|ensuring|reflecting|symboli[sz]ing|"
     r"showcasing|fostering|cultivating|encompassing|contributing to)\b",
     "Shallow -ing tail. End the sentence, or say who/what does it in a new sentence."),
    ("copula", "review", r"\b(?:serves|served|stands|functions|acts) as (?:a|an|the)\b",
     "'serves as / stands as'. Use 'is' when that is what it means."),
    ("hedge", "review", r"\b(?:could potentially|might possibly|may possibly|could possibly|might arguably|it is possible that)\b",
     "Stacked hedge. Keep one qualifier, or none if the result is measured."),
    ("connective", "review", r"(?:^|(?<=[.!?]\s))(?:Furthermore|Moreover|Additionally|In addition),",
     "Formulaic connective. Drop it, or join the sentences with the real relation (so, because, but)."),
    ("sales", "review", r"\b(?:groundbreaking|renowned|breathtaking|stunning|nestled|in the heart of|diverse array|"
     r"profound|exemplif(?:y|ies)|state[- ]of[- ]the[- ]art|cutting[- ]edge|game[- ]changer)\b",
     "Sales language. Use the plain description."),
    ("curly-quotes", "review", r"[“”]", "Curly double quotes. Use straight quotes (\")."),
]
_COMPILED = [(rid, strength, re.compile(pat, re.I | re.M), advice) for rid, strength, pat, advice in _RULES]
_DASH = re.compile(r"(?<=\S)\s?[—–]\s?(?=\S)|\s--\s")
_INLINE_BOLD = re.compile(r"(?<!\*)\*\*([^*\n]{1,60})\*\*(?!\*)")


def _prose_lines(markdown: str) -> list[tuple[int, str]]:
    """(line number, text) for the prose of a Markdown body. Code blocks, display maths, images, link targets,
    inline maths, citations and cross-references are blanked out so they cannot trigger a rule."""
    out: list[tuple[int, str]] = []
    in_code = in_math = False
    for n, raw in enumerate(markdown.splitlines(), 1):
        line = raw
        stripped = line.strip()
        if stripped.startswith("```") or stripped.startswith("~~~"):
            in_code = not in_code
            continue
        if in_code:
            continue
        if stripped.startswith("$$"):
            if not (stripped.endswith("$$") and len(stripped) > 4):
                in_math = not in_math
            continue
        if in_math:
            continue
        if stripped.startswith("<!--") or stripped.startswith("Table:"):
            line = re.sub(r"\{#[^}]*\}", "", line) if stripped.startswith("Table:") else ""
        line = re.sub(r"!\[([^\]]*)\]\([^)]*\)(\{[^}]*\})?", r"\1", line)  # keep caption text
        line = re.sub(r"\[([^\]]*)\]\((?:https?:|www\.)[^)]*\)", r"\1", line)
        line = re.sub(r"`[^`]*`", " ", line)
        line = re.sub(r"\$[^$\n]+\$", "X", line)
        line = re.sub(r"\[@[^\]]+\]|@(?:fig|tbl|eq):[\w-]+", "it", line)
        if re.fullmatch(r"\s*\|?[\s:|-]+\|?\s*", line or ""):
            continue  # table rule line
        if line.strip():
            out.append((n, line))
    return out


def lint(markdown: str) -> dict:
    """Find AI-writing tells in a Markdown body. Returns findings (line, rule, strength, excerpt, advice) and a
    summary with a verdict: 'clean', 'review' (weak tells only) or 'rewrite' (strong tells, or many weak ones)."""
    lines = _prose_lines(markdown)
    findings: list[dict] = []

    def add(n: int, rule: str, strength: str, text: str, start: int, end: int, advice: str) -> None:
        a, b = max(0, start - 30), min(len(text), end + 30)
        findings.append({"line": n, "rule": rule, "strength": strength,
                         "excerpt": ("…" if a else "") + text[a:b].strip() + ("…" if b < len(text) else ""),
                         "advice": advice})

    words = 0
    for n, text in lines:
        words += len(re.findall(r"[A-Za-z][A-Za-z'’-]*", text))
        for rid, strength, rx, advice in _COMPILED:
            for m in rx.finditer(text):
                add(n, rid, strength, text, m.start(), m.end(), advice)
        for m in _DASH.finditer(text):
            add(n, "dash", "fix", text, m.start(), m.end(),
                "Dash in prose. Use a full stop, comma, colon or brackets; write ranges as '2 to 3'.")
        s = text.strip()
        whole_line_bold = bool(re.fullmatch(r"(?:\d+[.)]\s*)?\*\*[^*]+\*\*[.:]?", s))  # a question / sub-title line
        if not whole_line_bold:
            for m in _INLINE_BOLD.finditer(text):
                add(n, "bold-decoration", "review", text, m.start(), m.end(),
                    "Bold inside prose or a list. Remove it (bold only the discussion questions).")
    # Repeated openings: three sentences in a row starting with the same word
    raw = markdown.splitlines()
    sentences = [s.strip() for n, t in lines if not raw[n - 1].lstrip().startswith(("#", "|", "Table:", "![", "**"))
                 for s in re.split(r"(?<=[.!?])\s+", t.strip().lstrip("-*0123456789.) ")) if len(s.split()) > 3]
    run = 1
    for prev, cur in zip(sentences, sentences[1:]):
        same = prev.split()[0].lower() == cur.split()[0].lower() and prev.split()[0].lower() not in ("the", "a", "-", "|")
        run = run + 1 if same else 1
        if run == 3:
            findings.append({"line": 0, "rule": "repeated-openings", "strength": "review", "excerpt": cur[:80],
                             "advice": f"Three sentences in a row start with '{cur.split()[0]}'. Merge or vary them."})
    counts = Counter(f["strength"] for f in findings)
    by_rule = Counter(f["rule"] for f in findings)
    weak_per_k = counts.get("review", 0) * 1000 / max(words, 1)
    verdict = "rewrite" if counts.get("fix", 0) or weak_per_k > 6 else "review" if counts.get("review", 0) else "clean"
    findings.sort(key=lambda f: (f["strength"] != "fix", f["line"]))
    return {
        "summary": {"words": words, "strong_tells": counts.get("fix", 0), "weak_tells": counts.get("review", 0),
                    "weak_per_1000_words": round(weak_per_k, 1), "by_rule": dict(by_rule), "verdict": verdict},
        "findings": findings,
    }
