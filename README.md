# How to compare two Excel data extraction sheets for a systematic review

Two reviewers recorded **12** for the same outcome. One entered **hours**, the other **days**. A value-only comparison would mark them as equal.

This exercise uses eight invented rows per reviewer. You can work through it in a spreadsheet without installing anything. No real participants, papers or treatment results are represented.

[Reviewer A](reviewer-A.tsv) · [Reviewer B](reviewer-B.tsv)

## A five-minute reconciliation exercise

1. Import each TSV as a separate worksheet, named A and B. Choose tab as the separator, with all fields formatted as text. Work on copies.
2. Identify one measurement using five fields together. Here we use study, outcome, arm, time and measure. Keep units outside the key to catch mismatches. Use your protocol to decide whether extra fields such as analysis population, report ID or model are required for your review. Never drop them just to make rows line up.
3. Count matches within each sheet and across sheets. A missing match and a duplicate need separate review. Pair only keys that occur exactly once on each side. Repeat from the other sheet to catch B-only rows.
4. Compare the value, unit and source separately, including blanks. Return to the source to resolve discrepancies. Record both original entries, who checked, the agreed result, its location and the reason for the decision.

### Try it in Excel

In I2 of sheet A, count exact matches for columns A–E in sheet B. Fill down to row 9 for this exercise. To check duplicates within A, replace each `B!` with `A!`. For the reverse check put the formula on B with `A!` as the target. The sample uses the English formula separator.

```excel
=SUMPRODUCT(--EXACT(B!$A$2:$A$9,A2),--EXACT(B!$B$2:$B$9,B2),--EXACT(B!$C$2:$C$9,C2),--EXACT(B!$D$2:$D$9,D2),--EXACT(B!$E$2:$E$9,E2))
```

A count of 1 on both sides only tells you a row can be compared. Find that single matching row by all five fields. For R01 on Day 7, compare `=EXACT(A!F2,B!F3)` and `=EXACT(A!G2,B!G3)`. The first is TRUE. The second is FALSE. Sorting by study alone would also confuse Day 7 with Day 30.

## Answer key

| Key | Lines in A / B | What to discuss |
|---|---|---|
| R01 · Wait · Day 7 | 2 / 3 | 12 hours versus 12 days. Recheck units. |
| R01 · Wait · Day 30 | 4 / 2 | Same text. Different input positions. |
| R02 · Steps | 3 / 6 | 1650 versus 1560. Check the original value. |
| R03 · Score | 5 / absent | Locate the missing extraction. |
| R04 · Visits | 6 / 4 and 5 | Two entries in B. Check whether the key lacks a subgroup. |
| R05 · Pace | 7 / 7 | B omitted the figure reference. |
| R06 · Sleep | 8 / 8 | Table 3 versus Table S3. Check both locations. |
| R07 · Rating | 9 / 9 | Same text on both sides. |

Eight keys, six requiring review. Agreement does not establish accuracy. This fictional exercise has no underlying paper, so there is no basis to choose a winning value.

For background see [Cochrane Handbook, chapter 5](https://www.cochrane.org/authors/handbooks-and-manuals/handbook/current/chapter-05) and [one team's open-source comparison workflow](https://pmc.ncbi.nlm.nih.gov/articles/PMC10691069/). Neither organization endorses this example.

Please do not post unpublished data, patient information or private extraction sheets here.

## Optional offline checker

The exercise above works on its own. I built [ReviewPair, a US$14 offline checker](https://yuanqitmas.gumroad.com/l/reviewpair?utm_source=github&utm_medium=tutorial&utm_campaign=reviewpair_pilot_01) for teams who want to compare the same eight columns and export a reconciliation log. I receive the proceeds from purchases. The price covers one team on one project. No purchase is needed to use this tutorial.
