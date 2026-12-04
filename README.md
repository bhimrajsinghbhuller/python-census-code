# python-census-code

Matches a list of US companies to the Census Business Register inside a Census research data center, with one click and no arguments.

## What it does

1. Finds the company workbook ("Census candidates by year") and every Business Register file on its own
2. Tidies company and register names into one form, with upper case, no punctuation and no legal endings such as INC or LLC
3. Keeps only register rows that share a company's distinctive word, which cuts millions of rows to a short list
4. Scores how alike the names are, with a bonus for the same state or city and a penalty for another state
5. Grades the best register firm for each company from 1 (exact name, same state) to 4 (close name, check by hand)

## How to run

Bring `match_candidates_to_br.py` and the company workbook into the research data center through the usual import process. Then press Run in Spyder or IDLE, or type

```bash
python match_candidates_to_br.py
```

The settings at the top of the file set the workbook name, the register files, the years and the output folders. Leave them as they are to let the program search on its own.

It needs Python 3.6 or newer and pandas 1.0 or newer. It uses openpyxl, rapidfuzz, pyarrow and pyreadstat when they are installed, and runs without them.

## What it writes

Everything goes next to the script.

- `census_match_CONFIDENTIAL_do_not_release` holds every match with register names, firm numbers and the run log, and never leaves the data center
- `census_match_for_disclosure_review` holds rounded counts only, with small cells suppressed and a note for the reviewer
- `census_match_paths.txt` lists the files the program used. Edit a line to fix a wrong pick, or delete the file to search again

A stopped run picks up from its last checkpoint when run again.

## Slides

`slides/census_matching_method.pdf` is a three slide deck on the method, how each step works and one company traced from start to finish. `slides/speaker_notes.md` holds the notes for each slide.

## Data

No data is in this repository. The company workbook and all Census files stay out of it, and `.gitignore` blocks the output folders and common data file types.
