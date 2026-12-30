# How to compare two Excel data extraction sheets for a systematic review

**Both reviewers entered 12. Would you mark this result as a match?**

| R01 · Mean waiting time · Day 7 | Value | Unit | Source |
|---|---:|---|---|
| Reviewer A, row 2 | 12 | hours | Table 2 |
| Reviewer B, row 3 | 12 | days | Table 2 |

Checking the numbers alone misses the difference in units. Comparing row 2 with row 2 is worse. Reviewer B put the **Day 30** result first.

[Try the free Excel exercise](#try-it-in-excel) · [Check your answers](#answer-key) · [Preview the log](#a-duplicate-in-the-review-log) · [Offline checker, US$14](#when-the-offline-checker-fits)

**Running a review meeting?** [Download the one-page worksheet (PDF)](ReviewPair-meeting-worksheet.pdf?raw=1). Print it or save a copy to type in the three questions. The discussion key is on the same page. Share a blank copy with your co-reviewer and compare notes.

## Try it in Excel

Download [Reviewer A](reviewer-A.tsv) and [Reviewer B](reviewer-B.tsv) from their file pages using **Download raw file**. Each file contains eight fictional records. You can do the whole exercise in Excel.

1. Import each tab-separated file into a separate worksheet in the same workbook. Name the sheets `A` and `B`. Keep the headers in row 1 and import columns A–H as **Text**. Leave I–J as **General** so formulas calculate.
2. Match the first five fields together — study, outcome, arm, time and measure. Leave the unit out of the key so a disagreement stays visible.
3. In both sheets, label I1 `Other sheet` and J1 `This sheet`. Use the formulas below and fill down to row 9.

**A!I2** counts matches in B.

```excel
=SUMPRODUCT(--EXACT(B!$A$2:$A$9,A2),--EXACT(B!$B$2:$B$9,B2),--EXACT(B!$C$2:$C$9,C2),--EXACT(B!$D$2:$D$9,D2),--EXACT(B!$E$2:$E$9,E2))
```

**B!I2** checks the reverse direction so a record found only in B is visible too.

```excel
=SUMPRODUCT(--EXACT(A!$A$2:$A$9,A2),--EXACT(A!$B$2:$B$9,B2),--EXACT(A!$C$2:$C$9,C2),--EXACT(A!$D$2:$D$9,D2),--EXACT(A!$E$2:$E$9,E2))
```

**J2 on both sheets** counts occurrences on the current sheet, including the row itself.

```excel
=SUMPRODUCT(--EXACT($A$2:$A$9,A2),--EXACT($B$2:$B$9,B2),--EXACT($C$2:$C$9,C2),--EXACT($D$2:$D$9,D2),--EXACT($E$2:$E$9,E2))
```

These formulas use English function names and commas. The ranges stop at row 9 for this example. Adjust each range to the last data row of the sheet being searched when working on copies of your own tables.

### Check your counts

| Cell | Expected | What it tells you |
|---|---:|---|
| A!I5 | 0 | B has no matching R03 record. |
| A!I6 | 2 | B has two candidates for R04. |
| B!J4 and B!J5 | 2 each | Both entries share the same key within B. |

Only compare a pair when **I and J both equal 1**. Find the corresponding row by all five fields. For R01 at Day 7, try `=EXACT(A!F2,B!F3)` for value and `=EXACT(A!G2,B!G3)` for unit. You should see TRUE and FALSE. Check source locations and blanks separately.

## Answer key

| Key | Rows in A / B | What to discuss |
|---|---|---|
| R01 · Wait · Day 7 | 2 / 3 | 12 hours versus 12 days. Recheck units. |
| R01 · Wait · Day 30 | 4 / 2 | Same text in different positions. |
| R02 · Steps | 3 / 6 | 1650 versus 1560. Check the original value. |
| R03 · Score | 5 / absent | Locate the missing extraction. |
| R04 · Visits | 6 / 4 and 5 | Two entries in B. Check whether the key lacks a subgroup. |
| R05 · Pace | 7 / 7 | B omitted the figure reference. |
| R06 · Sleep | 8 / 8 | Table 3 versus Table S3. Check both locations. |
| R07 · Rating | 9 / 9 | Same text on both sides. |

**Eight keys, six to review, two with matching text.** Agreement does not establish accuracy. There is no underlying paper for these invented rows, so we cannot choose the correct entry.

## A duplicate in the review log

Look at R04. Picking the first match would make both reviewers appear to agree on 32 visits. It would also hide the second source. Here are the three entries to keep for the meeting, shown in a condensed view of the ReviewPair export.

| Original row | Visits | Source |
|---|---:|---|
| A · 6 | 32 | Table S1 |
| B · 4 | 32 | Table S1 |
| B · 5 | 31 | Table S2 |

Ask whether the tables describe different groups. For a real review, follow your protocol and check the paper. If you need an additional field such as subgroup, population or report ID to identify a measurement, preserve it. Record the decision, agreed value and unit, verified source, reason, reviewer and date.

### When the offline checker fits

If you want to repeat this check before a meeting, I built [ReviewPair for a one-time US$14 payment](https://yuanqitmas.gumroad.com/l/reviewpair?utm_source=github&utm_medium=tutorial&utm_campaign=reviewpair_pilot_01). The price covers one team on one project. I receive the proceeds from purchases.

- Paste the eight columns from each sheet into the offline tool in desktop Chrome or Edge. It accepts up to 1,000 rows per reviewer. It does not open `.xlsx` files directly.
- Export a tab-separated log with both entries, row numbers and seven blank decision fields. This example produces ten data rows because the three R04 entries stay separate.
- The checker trims outer spaces and compares text exactly. Use it only if the five fields identify each measurement. The team resolves the differences.

Use only published, study-level information. For questions about the exercise, [open an issue](https://github.com/yoshikiarshy-lab/systematic-review-extraction-check/issues) with the fictional row and the result you expected. Please keep patient information, unpublished data and private workbooks out of issues.

Further reading includes the [Cochrane Handbook, chapter 5](https://www.cochrane.org/authors/handbooks-and-manuals/handbook/current/chapter-05) and [one team's open-source comparison workflow](https://pmc.ncbi.nlm.nih.gov/articles/PMC10691069/). Neither source endorses this example.
