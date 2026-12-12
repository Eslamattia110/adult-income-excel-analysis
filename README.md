# Who earns over $50k?

An Excel analysis of 48,842 people from the 1994 US census, built to answer one
question a business actually asks:

**Which factors separate the people who earn over $50,000 from the rest, and which of
them would you act on if you were pricing a premium product or planning a pay review?**

Open `adult_income_analysis.xlsx` and start at the **Read me** sheet. It has four sheets:
Read me, Data, Analysis, Dashboard.

## What is in the workbook

| Sheet | What it holds |
|---|---|
| **Read me** | The question, the source, what each sheet does, and the limits of the data |
| **Data** | The clean table: 48,842 rows as an Excel Table called `Data`, with derived age band, hours band and a 1/0 flag for "earns over 50K" |
| **Analysis** | Four summary tables (education, occupation, age band, hours worked), each built with `COUNTIFS` / `SUMIFS` over `Data` |
| **Dashboard** | Five KPI cells, four charts and a short written read of what the numbers say |

Everything on Analysis and Dashboard is a formula, so filtering the `Data` table moves
the summaries with it. The workbook is deliberately plain: no macros, no hidden sheets,
no clever arrays. Someone should be able to open it in an interview and trace any number
back to a column.

## The data

UCI Machine Learning Repository, **Adult** (Census Income), dataset 2, CC BY 4.0.
<https://archive.ics.uci.edu/dataset/2/adult>

Becker, B. and Kohavi, R. (1996). *Adult*. UCI Machine Learning Repository.

The file is the 1994 census extract: 48,842 people, 14 columns (age, workclass,
education, education-num, marital status, occupation, relationship, race, sex, capital
gain, capital loss, hours per week, native country, income band). **23.9% (11,687
people)** earn over $50k. `scripts/load_data.py` rebuilds the clean CSV from the UCI zip;
the raw file is not committed.

Cleaning was small but it matters: the test file ships with a junk first line and labels
ending in a dot (`>50K.`), `?` marks missing values (2,799 in workclass, 2,809 in
occupation, 857 in native country), and I dropped `fnlwgt` because it is a census
sampling weight that tells you nothing about a person's income.

## What the numbers show

**1. Education moves the most, and the big step is not the one people expect.**

| Highest level | People | Earn over $50k |
|---|---|---|
| Prof-school | 834 | 74.0% |
| Doctorate | 594 | 72.6% |
| Masters | 2,657 | 54.9% |
| Bachelors | 8,025 | 41.3% |
| Some-college | 10,878 | 19.0% |
| HS-grad | 15,784 | 15.9% |
| Preschool | 83 | 1.2% |

High school to bachelor's multiplies the rate by 2.6. Bachelor's to master's adds 13
points. The degree that pays is the first one.

**2. Hours worked separates almost as sharply as education.**

| Hours per week | People | Earn over $50k |
|---|---|---|
| 1-29 | 6,151 | 6.7% |
| 30-39 | 5,536 | 12.4% |
| 40 | 22,803 | 21.3% |
| 41-49 | 4,671 | 34.6% |
| 50+ | 9,681 | 42.6% |

Half the workforce works exactly 40 hours and sits at 21%. The 9,681 people working 50+
hours clear $50k twice as often.

**3. Age peaks in the middle, not at the top.** 45-54 is the highest band at 39.4%,
35-44 is 33.3%, 55-64 falls back to 32.2%, and 65+ drops to 20.5% because retirement
starts. 17-24 is 1.1%: almost nobody at that age is over $50k in 1994.

**4. Occupation and sex repeat the same story from another angle.** Exec-managerial
48%, professional specialty 45%, versus 4% for other-service and 1% for private
household service. Men clear $50k 30.4% of the time, women 10.9%. That is a 1994
number and it is one of the reasons the dataset is worth reading carefully rather than
just charting.

## What this means in practice

- If you are targeting a premium product, education, occupation and hours are the three
  fields that carry the signal, and all three are usually available before you spend
  anything on a customer.
- The bands overlap heavily: graduates hold the high-paying occupations and work longer
  hours. This workbook shows **association, not cause**. Nothing here says a master's
  degree causes a higher salary.
- The dollar figures are 1994 dollars. A $50k threshold then is roughly $110k today, so
  the shares are not directly comparable to a modern salary band.

## Files

```
adult_income_analysis.xlsx   the workbook
data/                        where the raw and clean CSVs land (not committed)
scripts/load_data.py         downloads the UCI zip, cleans it, writes data/adult_clean.csv
scripts/build_workbook.py    builds the workbook from that CSV
```

```bash
pip install -r requirements.txt
python scripts/load_data.py
python scripts/build_workbook.py
```

---

Islam Attia — data analyst working with SQL, Python, Excel and Power BI.
