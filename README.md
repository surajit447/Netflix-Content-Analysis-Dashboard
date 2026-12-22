# Netflix Content Analysis Dashboard

An end-to-end data analytics project: raw Netflix catalog data is cleaned in **Microsoft Excel** and analysed in an interactive **Power BI** dashboard. The dashboard shows what Netflix offers (movies vs TV shows), when content was added, which countries and genres dominate, and who the content is rated for.

![Dashboard overview](screenshots/dashboard_overview.png)

---

## Table of Contents

1. [Project Objective](#1-project-objective)
2. [Tools & Technologies](#2-tools--technologies)
3. [Dataset](#3-dataset)
4. [Project Workflow](#4-project-workflow)
5. [Step 1: Data Cleaning in Excel](#5-step-1-data-cleaning-in-excel)
6. [Step 2: Data Preparation in Power BI](#6-step-2-data-preparation-in-power-bi)
7. [Step 3: Data Model & DAX](#7-step-3-data-model--dax)
8. [Step 4: Dashboard Design](#8-step-4-dashboard-design)
9. [Key Insights](#9-key-insights)
10. [Challenges & Solutions](#10-challenges--solutions)
11. [Project Structure](#11-project-structure)
12. [How to Open the Project](#12-how-to-open-the-project)
13. [Screenshots](#13-screenshots)
14. [Learning Outcomes](#14-learning-outcomes)
15. [Future Improvements](#15-future-improvements)
16. [Author](#16-author)

---

## 1. Project Objective

- Clean and prepare the Netflix titles dataset using Excel formulas and tools.
- Build an interactive Power BI dashboard on the cleaned data.
- Answer business questions such as:
  - How is the catalog split between movies and TV shows?
  - How has the amount of content added each year changed?
  - Which countries and genres contribute the most titles?
  - Which audience ratings are most common?

## 2. Tools & Technologies

| Area | Tools |
|---|---|
| Data cleaning | Microsoft Excel (Power Query import, formulas, Excel Tables, Go To Special, filters) |
| Excel functions used | `TRIM`, `CLEAN`, `IF`, `IFERROR`, `LEFT`, `FIND`, `MID`, `VALUE`, `DATE`, `MATCH`, `INDEX`, `VLOOKUP`, `TEXT`, `YEAR`, `MONTH`, `COUNTIF`, `COUNTBLANK`, `SUMPRODUCT` |
| Data modelling & visualisation | Power BI Desktop (Power Query, data model, DAX) |
| Design | Custom dark Netflix-style theme, AI-generated background image |

## 3. Dataset

- **File:** `netflix_titles.csv`
- **Source:** Kaggle, *Netflix Movies and TV Shows* (add your dataset link here)
- **Size:** 7,787 rows and 12 columns
- **Coverage:** titles added to Netflix from January 2008 to January 2021, with release years from 1925 to 2021

| Column | Description |
|---|---|
| `show_id` | Unique ID of the title |
| `type` | Movie or TV Show |
| `title` | Name of the title |
| `director` | Director(s) |
| `cast` | Cast members |
| `country` | Country or countries of production |
| `date_added` | Date the title was added to Netflix |
| `release_year` | Original release year |
| `rating` | Audience rating (TV-MA, TV-14, PG-13, ...) |
| `duration` | Minutes (movies) or seasons (TV shows) |
| `listed_in` | Genres |
| `description` | Short summary |

**Suitability check:** before starting, the dataset was profiled. It has a unique `show_id` for every row, no duplicate titles, clear Movie/TV Show types, and date, country, genre and rating fields that support every planned chart. It has no numeric measures such as revenue or views, so the analysis is based on counts, trends and mix.

## 4. Project Workflow

```
Raw CSV  ->  Excel cleaning  ->  Cleaned workbook  ->  Power BI (Power Query)  ->  Data model + DAX  ->  Dashboard
```

## 5. Step 1: Data Cleaning in Excel

### 5.1 Importing the data safely
The CSV was imported with **Data > From Text/CSV** using **UTF-8** encoding and with automatic type detection turned off, so every column was loaded as text. The original data was kept on a `Raw_Data` sheet and all work was done on a copy named `Clean_Data`, formatted as an Excel Table (`tblNetflix`).

### 5.2 Data profiling
Before cleaning, the data was audited with `COUNTA`, `COUNTBLANK` and a unique-ID check. Findings:

| Issue found | Count |
|---|---|
| Missing `director` | 2,389 |
| Missing `cast` | 718 |
| Missing `country` | 507 |
| Missing `date_added` | 10 |
| Missing `rating` | 7 |
| Duplicate `show_id` | 0 |
| `date_added` stored as text, some with extra spaces | all rows |
| `duration` mixing "90 min" and "4 Seasons" | all rows |
| Several countries or genres in a single cell | most rows |

**Duplicate check:** Excel's **Remove Duplicates** tool found no duplicate values. The screenshot was taken before the garbled text was repaired.

![Duplicate check in Excel](screenshots/excel_duplicate_check.png)

### 5.3 Cleaning steps performed

1. **Fixed the import.** Titles such as `3%`, `7:19`, `23:59` and `50/50` had been auto-converted to numbers, dates and times, and special characters (for example *João*) were garbled. Re-importing as UTF-8 text fixed both.
2. **Removed extra spaces** from text columns with `TRIM(CLEAN(...))`.
3. **Converted `date_added` to a real date** with a `DATE`, `MATCH`, `LEFT`, `MID` and `FIND` formula, creating `Date_Added_New`.
4. **Created date helper columns:** `Year_Added`, `Month_Added` (`TEXT`) and `Month_Num` for correct month sorting.
5. **Handled missing values:**
   - `director`, `cast`, `country` filled with `Unknown`
   - `rating` filled with `Not Rated`
   - the 10 rows with no `date_added` removed (0.13% of the data)
6. **Split `duration`** into two numeric columns: `Movie_Minutes` (movies) and `TV_Seasons` (TV shows).
7. **Created `Primary_Country`** (first listed country) and `Country_Count` (number of countries per title).
8. **Grouped ratings** into Kids, Teens, Adults and Not Rated using a lookup table and `VLOOKUP`, creating `Rating_Group`.
9. **Repaired garbled text** in `title`, `director`, `cast` and `description` by matching each row to the correct UTF-8 import with `INDEX` and `MATCH` on `show_id`.
10. **Built a `Data_Audit` sheet** with before and after checks.

### 5.4 Before and after

| Check | Before | After |
|---|---|---|
| Total rows | 7,787 | 7,777 |
| Missing director | 2,389 | 0 (2,379 set to `Unknown`) |
| Missing cast | 718 | 0 (718 set to `Unknown`) |
| Missing country | 507 | 0 (506 set to `Unknown`) |
| Missing date_added | 10 | 0 (rows removed) |
| Missing rating | 7 | 0 (set to `Not Rated`) |
| Duplicate `show_id` | 0 | 0 |
| Garbled characters | 1,142 cast rows | 0 |

> The small differences in the director and country rows come from the 10 deleted rows, which all had no director and one of which had no country.

Final cleaned content: **7,777 titles**, of which **5,377 are movies** and **2,400 are TV shows**. The formula columns were kept in the workbook so the cleaning logic stays visible.

## 6. Step 2: Data Preparation in Power BI

The cleaned Excel table was loaded into Power BI and three queries were created in Power Query:

| Query | Purpose |
|---|---|
| `Netflix` | Main table, loaded from the `tblNetflix` table. Data types set, empty strings in the numeric columns replaced with `null` |
| `Genres` | Reference of `Netflix`. `listed_in` split by `", "` into rows, trimmed, renamed to `Genres` (one row per title and genre) |
| `Countries` | Reference of `Netflix`. `country` split by `", "` into rows, trimmed, `Unknown` removed (one row per title and country) |

Splitting genres and countries into their own tables lets a title that belongs to several genres or was made in several countries be counted correctly in each.

![Power Query Editor](screenshots/power_query.png)

## 7. Step 3: Data Model & DAX

### Data model

`Netflix` is the main table. `Genres` and `Countries` connect to it through `show_id` (many-to-one).

![Data model](screenshots/data_model.png)

### DAX measures

```DAX
Total Titles         = COUNTROWS(Netflix)
Movies               = CALCULATE([Total Titles], Netflix[type] = "Movie")
TV Shows             = CALCULATE([Total Titles], Netflix[type] = "TV Show")
Movie %              = DIVIDE([Movies], [Total Titles])
TV Show %            = DIVIDE([TV Shows], [Total Titles])
Latest Addition Year = MAX(Netflix[Year_Added])
Avg Movie Length     = AVERAGE(Netflix[Movie_Minutes])
```

### Calculated columns

```DAX
Rating Display = IF(Netflix[rating] IN {"TV-MA","TV-14","TV-PG","R","PG-13"}, Netflix[rating], "Others")

Rating Order   = SWITCH(Netflix[Rating Display], "TV-MA",1, "TV-14",2, "TV-PG",3, "R",4, "PG-13",5, 6)
```

`Rating Order` is used to sort the rating chart so that "Others" is shown last.

## 8. Step 4: Dashboard Design

The dashboard is a single 1920 x 1080 page with a dark Netflix-inspired theme (red `#E50914`, black and grey).

| Section | Visual | What it shows |
|---|---|---|
| Filters | 4 dropdown slicers | Type, Year Added, Country, Rating |
| KPI cards | 4 cards | Total Titles, Movies, TV Shows, Latest Addition Year |
| Movies vs TV Shows | Donut chart | Share of movies and TV shows |
| Content Added by Year | Area chart | Titles added to Netflix each year |
| Top 5 Countries | Bar chart (Top N filter) | Countries with the most titles |
| Top 5 Genres | Bar chart (Top N filter) | Most common genres |
| Rating Distribution | Column chart | Titles by rating (top 5 ratings + Others) |

Design choices: consistent card styling, a two-colour donut for Movies and TV Shows, and a note that 2021 is a partial year.

## 9. Key Insights

- **Movies dominate the catalog:** 5,377 movies (69.1%) against 2,400 TV shows (30.9%).
- **Content additions took off in 2016:** very few titles were added before 2015, then additions climbed to **2,153 in 2019** and 2,009 in 2020.
- **2021 looks low because it is incomplete:** the data ends in January 2021 (117 titles).
- **The United States leads** with 3,290 titles, followed by India (990), the United Kingdom (721), Canada (412) and France (349). Titles are counted in every country that produced them.
- **Top genres:** International Movies (2,437), Dramas (2,106), Comedies (1,471), International TV Shows (1,198) and Documentaries (786).
- **Content targets adults and teens:** TV-MA (2,861) and TV-14 (1,928) are by far the most common ratings.
- **Most movies run 91 to 120 minutes** (2,577 titles), and about two-thirds of TV shows (1,608 of 2,400) have only one season.

## 10. Challenges & Solutions

| Challenge | Solution |
|---|---|
| Titles like `3%` and `23:59` were converted to numbers and times by Excel | Re-imported the CSV with type detection off, every column as text |
| Special characters were garbled (for example *JoÃ£o*) | Re-imported using UTF-8 encoding and replaced the damaged text by matching on `show_id` |
| `date_added` was text with leading spaces | Used `TRIM` and a locale-independent `DATE` formula |
| Year column displayed as a date (12-07-1905) | Changed the cell format from Date to Number |
| Multiple countries and genres in one cell | Created separate `Countries` and `Genres` tables in Power Query |
| Excel formulas returning `""` caused number-conversion errors in Power BI | Replaced empty strings with `null` in Power Query |
| Chart numbers shown as 8K, 5K, 2K | Set Display units to None on cards and data labels |
| "Others" appearing in the middle of the rating chart | Added a `Rating Order` column to control the sort order |

## 11. Project Structure

```
Netflix-Content-Analysis-Dashboard/
├── Dataset/                          # raw CSV and cleaned Excel workbook
├── Logo/                             # logo images
├── screenshots/                      # images used in this README
├── Themes/                           # dashboard theme files
├── Netflix_Content_Analysis.pbix     # Power BI dashboard
├── Netflix_Content_Analysis.pdf      # PDF document
└── README.md
```

![Project folder](screenshots/project_folder.png)

## 12. How to Open the Project

1. Install **Power BI Desktop** (free) and **Microsoft Excel**.
2. Open `Netflix_Content_Analysis.pbix`.
3. If Power BI shows a data-source error, go to **Home > Transform data > Data source settings > Change Source** and point it to the location of `netflix_titles.xlsx` on your computer.
4. Click **Refresh** to reload the data.

## 13. Screenshots

### Dashboard in Power BI Desktop
![Power BI report view](screenshots/powerbi_report_view.png)

The other screenshots appear next to the steps they illustrate: [duplicate check](#52-data-profiling), [Power Query](#6-step-2-data-preparation-in-power-bi), [data model](#7-step-3-data-model--dax) and [project folder](#11-project-structure).

## 14. Learning Outcomes

- Profiling a real dataset and deciding whether it fits a project.
- Cleaning data in Excel with formulas, filters and Power Query, and documenting every step with a before/after audit.
- Handling missing values, text encoding problems, date conversion and multi-value columns.
- Building a star-style data model and writing DAX measures.
- Designing a clear, themed dashboard with slicers, KPIs and charts.

## 15. Future Improvements

- Add a second page: movie length distribution, TV seasons, release-year trend and top directors.
- Add a map of titles by country.
- Add a key-insights text panel on the dashboard.
- Publish the report to Power BI Service and schedule a refresh.

## 16. Author

**Surajit Patra**

- LinkedIn: www.linkedin.com/in/surajit-patra-709b24269
- Gmail: surajitpatra.official@gmail.com

---

*This project was created for learning and portfolio purposes. Netflix is a trademark of Netflix, Inc. The dataset is publicly available data and is not affiliated with or endorsed by Netflix.*
