# Speaker notes

## Slide 1, Finding our companies in the Census

The question is whether we can find each of our 817 companies outside Compustat in the Census Business Register, so we can study them with Census data.

The top half is one company from our list, Kitware, beside two names from the register. The bottom row is the program.

Two things. First, the same company is written differently. Our list says Kitware (United States), and the register says KITWARE INC. Second, there are look-alikes, like the KITWARE SOLUTIONS LLC test row in Dallas, which is a different company.

The program deals with both in one click inside the research data center. It tidies the names, shortlists register names that share a key word, then scores and grades each pair and keeps the best.

The 817 companies wrote 5,076 artificial intelligence papers from 2013 to 2025, counted with fractional credit. Compustat firms already link to the register through the existing bridge, so only these need matching.

One caveat. A grade 4 match is not sure, and we check it by hand.

So for each company it can find, the program gives the register firm identifier and a grade that says how far to trust it, and it says plainly when there is no match.

----------------------------------------
FAQs (backup for questions, not read aloud)
- Which companies are on the list? The 817 United States companies from the audited list, none a Compustat firm or owned by one in the years their papers count
- Why not match the Compustat firms too? They already link to the register through the existing bridge
- Does any register data leave the data center? No, only rounded counts go to disclosure review, with small cells suppressed
- How does it cope with millions of rows? It finds the files itself, reads 100,000 rows at a time and saves a checkpoint after each file

## Slide 2, How each step works

Now the four steps, one box each, with Kitware as the example.

The boxes read left to right, top then bottom, in the same order as the steps on the first slide.

Two things. First, tidying is what makes the two spellings meet. The crossed-out parts are removed, so Kitware (United States) and KITWARE INC both become KITWARE. Second, the shortlist keeps the run small. A register row stays only if it shares the company's key word, so on a test register 120,000 rows fell to about 6,600 for all companies together, before any scoring. An exact tidied name is kept in any state.

The score mixes letter-by-letter spelling, three-letter pieces and whole words, with these weights. The same state and the same city each add 0.05, and another state takes away 0.15, which only orders matches within a grade. Kitware against KITWARE INC is the same tidied name in the same state, and KITWARE is a rare name, so it is grade 1 even though the cities differ.

One caveat. The test register has 120,000 rows, and each real register year has millions.

So every step is a plain rule, and every match comes with its grade.

----------------------------------------
FAQs (backup for questions, not read aloud)
- What counts as a key word? Any company word that is not generic and not a number, and only the longest one, or any of five letters or more, can open a shortlist, with one wrong letter allowed in words of six letters or more
- Why do GROUP, TECH and RESEARCH not count? They are on a fixed list of generic words that never open a shortlist and weigh 0.3 in the word overlap
- What is a rare name? One whose words appear in no more than 30 register names, and only a rare name can reach grade 1 in another city or grade 2 in another state
- What is letter-by-letter spelling? Jaro-Winkler similarity, which rewards names that agree at the start
- What does the alias do? FMR is added as a known register name for Fidelity, taken from public sources

## Slide 3, Kitware, start to finish

Last, Kitware from start to finish, on a test register.

The columns are the steps, and each box is Kitware at that step. The red path is the match, and the dashed grey path is the look-alike.

Two things. First, the look-alike never gets scored. KITWARE SOLUTIONS LLC shares only the word and sits in Texas, so it stops at the shortlist. Second, KITWARE INC has the same tidied name in the same state, New York, so it is grade 1. The cities differ, but Kitware is a rare name, so the same state is enough.

The firm identifier and grade stay in the confidential folder inside the data center, and disclosure review gets only rounded counts of all the matches.

The tiles at the bottom are the same program on test registers with firms we hid. It found 17 of 17 planted firms, 51 of 51 hard spellings and 35 of 35 holdout firms, and no planted firm went to the wrong register firm.

One caveat. On the hard test, three look-alikes became the best match for companies we had not planted, all at grade 3 or 4, which is why those grades are checked by hand.

So the program is ready to run on the real register, and every match it finds says how far to trust it.

Thank you.

----------------------------------------
FAQs (backup for questions, not read aloud)
- Are these real register names? No, we built these rows, since real register names cannot leave the data center
- Does the city have to match for grade 1? Not for a rare name like Kitware, and a matching city adds 0.05 to the score
- What if the look-alike were also in New York? It would be shortlisted, but without the same tidied name it can only reach grade 3 or 4, below KITWARE INC
- What if two register firms score close together? The five best stay in the confidential folder with the score gap, and we pick by hand
