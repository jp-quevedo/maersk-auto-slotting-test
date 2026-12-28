# Cycle Count Reconciliation (beta)

An automated post-count control for warehouse cycle counts, written in Python
with pandas. It checks that a count, its stock adjustments and the resulting
stock balance are consistent with each other.

## Context
This is an initial version of a larger automation project. The code was
generated with generative AI from my specification of the reconciliation
rules, and I reviewed, ran and validated it myself. The repository contains
no data files; file paths are placeholders from my local setup.

## What it does
1. Reads four Excel inputs (stock before the count, stock after, count
   results, posting records) and maps them to a common schema.
2. Stops if any count line is not completed.
3. Compares expected count quantities against the frozen stock.
4. Compares reported vs expected quantities inside the count, and checks that
   posted adjustments match the count variances.
5. Checks that stock after = stock before + net adjustments.
6. Writes one Excel file per type of discrepancy, plus a consolidated workbook.

## How I used AI
I defined the rules and the data structure, had the code generated in blocks,
reviewed each block, and validated it by running it and fixing issues from
error messages. I can read, modify and extend the code.

## Known limitations
- Paths, sheet names and column positions are hardcoded.
- Comparisons use concatenated string keys, so numeric formatting (5 vs 5.0)
  can create false mismatches.
- The column-difference detection only reports quantity differences.
- The posting check runs in one direction (postings not found in the count).

## Next steps
Move configuration to a separate file, replace string keys with typed merges,
and add tests.
