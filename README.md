# python-census-code

Matches a list of US companies to the Census Business Register inside a Census research data center, then pulls the matched firms' Census data. Each step is one program, run with one click and no arguments.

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

## Step 2, get the firm data

`get_firm_data.py` runs after the match. Put it in the same folder as the matcher and run it the same way, with no arguments.

```bash
python get_firm_data.py
```

1. Takes the newest `best_match.csv` from the match. Grades 1 and 2 are used as they are. To keep or drop any company by hand, add a column called `use` to `best_match.csv` and write yes or no next to it
2. Links each company to its firm in the Longitudinal Business Database through its register ids, only in the years the register saw the company (plus or minus one), then follows that firm through the years
3. Builds a firm by year table from the Longitudinal Business Database: establishments, employment, payroll, main industry, number of states and first year, with flags for a firm number change, a jump in employment, two firms in one year and a firm shared by two companies
4. Pulls the rows of those firms from the other project datasets it finds: the economic censuses, the annual surveys, capital spending, the Annual Business Survey, the Business Trends and Outlook Survey, the research and development surveys and the Compustat bridge. Every column is kept, and a few numbers (employment, payroll, sales, shipments, value added, capital spending and research spending) are also summed by company and year
5. Joins it all into one panel, `firm_year_panel.csv`, one row per company and year

It finds the files on its own and lists them in `firm_data_paths.txt`, which you can edit. The settings at the top set the grades used, the datasets, the years and the measure names. The measure names are guesses, so check them against each dataset's documentation. The worker files of the Longitudinal Employer-Household Dynamics are not pulled, since they are keyed by person and need a program of its own.

Everything goes next to the script. `firm_data_CONFIDENTIAL_do_not_release` holds the tables, one extract per dataset and the run log, and never leaves the data center. `firm_data_for_disclosure_review` holds rounded company counts only. A stopped run picks up from its last checkpoint.

## Slides

`slides/census_matching_method.pdf` is a three slide deck on the method, how each step works and one company traced from start to finish. `slides/speaker_notes.md` holds the notes for each slide.

## Data

No data is in this repository. The company workbook and all Census files stay out of it, and `.gitignore` blocks the output folders and common data file types.
