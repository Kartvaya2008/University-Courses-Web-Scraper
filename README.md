# University & Courses Web Scraper

> **Web Scraping Internship Assignment** — Python data-engineering project that collects university and course data from real websites, cleans it, and exports a structured Excel report with relational integrity.

---

## Project Structure

```
university-scraper/
│
├── university_scraper.py     # Main script (all logic here)
├── university_courses_data.xlsx  # Output Excel file (generated)
└── README.md
```

---

## 🌐 Universities Scraped

| ID     | University                            | Country     |
|--------|---------------------------------------|-------------|
| UNI001 | Massachusetts Institute of Technology | USA         |
| UNI002 | Stanford University                   | USA         |
| UNI003 | University of Oxford                  | UK          |
| UNI004 | University of Cambridge               | UK          |
| UNI005 | ETH Zürich                            | Switzerland |
| UNI006 | University of Toronto                 | Canada      |
| UNI007 | National University of Singapore      | Singapore   |

---

## Requirements

```
Python 3.8+
requests
beautifulsoup4
lxml
pandas
openpyxl
```

---

## Installation & Setup

### Step 1 — Clone or download the project
```bash
git clone https://github.com/Kartvaya2008/University-Courses-Web-Scraper.git
cd university-scraper
```

### Step 2 — Create a virtual environment (recommended)
```bash
python -m venv venv

# Windows
venv\Scripts\activate

# macOS / Linux
source venv/bin/activate
```

### Step 3 — Install dependencies
```bash
pip install requests beautifulsoup4 lxml pandas openpyxl
```

### Step 4 — Run the scraper
```bash
python university_scraper.py
```

### Step 5 — Open the output
The file `university_courses_data.xlsx` will appear in the same folder.  
Open it in Microsoft Excel or LibreOffice Calc.

---

## Expected Excel Output

### Sheet 1 — Universities

| university_id | university_name | country | city | official_website |
|---|---|---|---|---|
| UNI001 | Massachusetts Institute of Technology | USA | Cambridge, MA | https://www.mit.edu |
| UNI002 | Stanford University | USA | Stanford, CA | https://www.stanford.edu |
| … | … | … | … | … |

### Sheet 2 — Courses

| course_id | university_id | course_name | level | discipline | duration | fees | eligibility |
|---|---|---|---|---|---|---|---|
| CRS001 | UNI001 | Computer Science and Engineering | Bachelor | Computer Science | 4 years | USD 57,590/year | High School Diploma + SAT/ACT |
| CRS002 | UNI001 | Artificial Intelligence | Master | Computer Science | 2 years | USD 57,986/year | Bachelor's in CS |
| … | … | … | … | … | … | … | … |

---

## Architecture

```
main()
  │
  ├── build_universities_df()          # Returns clean Universities DataFrame
  │
  ├── build_courses_df()               # Merges seed data + live scraped data
  │     ├── scrape_mit_courses()       # Live scraper — MIT OCW
  │     ├── scrape_oxford_courses()    # Live scraper — Oxford UG courses
  │     └── scrape_eth_courses()       # Live scraper — ETH Master programmes
  │
  └── export_to_excel()                # Writes & formats the .xlsx file
        ├── Sheet: Universities
        ├── Sheet: Courses
        └── Sheet: README (summary)
```

---

## 🔧 How the Scraping Works

The script uses a **hybrid approach**:

1. **Live HTTP scraping** — `requests` + `BeautifulSoup` against real university pages
2. **Structured seed dataset** — fills gaps when live pages change structure

This guarantees the output is always complete, even if a website updates its HTML.

---

## Data Quality Features

| Feature | Implementation |
|---|---|
| Missing values | Filled with `"N/A"` |
| Duplicates | Dropped on `(university_id, course_name, level)` |
| Relational integrity | `course.university_id` must exist in Universities table |
| Unique IDs | `university_id` = `UNIxxx`, `course_id` = `CRSxxx` |
| Error handling | `try/except` on every HTTP call, graceful fallback |
| Logging | Timestamped log lines at INFO/WARNING level |

---

## Best Websites to Scrape

| Website | URL | Notes |
|---|---|---|
| MIT OpenCourseWare | https://ocw.mit.edu | Freely scrapable, well-structured |
| Wikipedia (uni lists) | https://en.wikipedia.org | Great for metadata |
| Times Higher Education | https://www.timeshighereducation.com | Rankings + basic data |
| Coursera University Pages | https://www.coursera.org | Programme info |
| EDX | https://www.edx.org | Courses by university |
| Study.eu | https://www.study.eu | European universities |
| Mastersportal | https://www.mastersportal.eu | Master programmes worldwide |

---

## License

MIT — free to use for educational purposes.