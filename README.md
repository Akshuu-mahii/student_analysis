# 🎓 Student Performance Analytics Dashboard

A professional, interactive web application for analyzing student academic performance. Built with Python, Streamlit, Pandas, and Plotly — suitable as a college mini-project or hackathon demonstration.

---

## Features

- **Dashboard Overview** — KPI cards: total students, average marks, pass rate, attendance, students needing support, and top performers
- **Student Records** — View, search, filter, add, edit, and delete student records; download as CSV
- **Performance Analytics** — Subject-wise stats, department/semester breakdowns, attendance bands, study hours analysis
- **Visualizations** — 9 interactive Plotly charts: bar, pie/donut, scatter, heatmap, histogram, box plot, and more
- **Students Needing Support** — Configurable criteria to flag at-risk students with individual recommendations
- **Student Details** — Per-student profile, subject marks, radar chart vs class average, personalized recommendations
- **Reports & Export** — Summary report, full data CSV, support list CSV, and printable browser report

---

## Project Structure

```
DA/
├── app.py                  # Main Streamlit application
├── sample_students.csv     # Sample dataset with 55 students
├── requirements.txt        # Python dependencies
└── README.md               # This file
```

---

## Setup Instructions

### Prerequisites

- Python 3.9 or higher
- pip (Python package manager)

### Step 1 — Clone or download the project

Place all files in a folder, for example:
```
C:\Users\YourName\Desktop\DA\
```

### Step 2 — (Recommended) Create a virtual environment

```bash
python -m venv venv
```

Activate it:

- **Windows (PowerShell):**
  ```powershell
  .\venv\Scripts\Activate.ps1
  ```
- **Windows (Command Prompt):**
  ```cmd
  venv\Scripts\activate.bat
  ```
- **macOS / Linux:**
  ```bash
  source venv/bin/activate
  ```

### Step 3 — Install dependencies

```bash
pip install -r requirements.txt
```

### Step 4 — Run the application

```bash
streamlit run app.py
```

The app will open automatically in your browser at `http://localhost:8501`.

---

## Using the Dashboard

### Loading Data

1. In the **sidebar**, click **"Load Sample Data"** to instantly load the 55-student demo dataset.
2. Or select **"Upload CSV"** to upload your own file.

### CSV Upload Format

Your CSV must include exactly these column headers:

| Column           | Type    | Range   | Description                  |
|------------------|---------|---------|------------------------------|
| StudentID        | Text    | —       | Unique student identifier    |
| Name             | Text    | —       | Full name                    |
| Department       | Text    | —       | Department name              |
| Semester         | Integer | 1–10    | Semester number              |
| Math             | Number  | 0–100   | Math marks                   |
| Physics          | Number  | 0–100   | Physics marks                |
| Chemistry        | Number  | 0–100   | Chemistry marks              |
| English          | Number  | 0–100   | English marks                |
| ComputerScience  | Number  | 0–100   | Computer Science marks       |
| Attendance       | Number  | 0–100   | Attendance percentage        |
| StudyHours       | Number  | 0–24    | Daily study hours            |
| AssignmentScore  | Number  | 0–100   | Assignment score             |

### Filters

Use the sidebar filters to narrow results by:
- Department (multi-select)
- Semester (multi-select)
- Student name (text search)

All charts and metrics update instantly based on the active filters.

---

## Grading System

| Grade | Marks Range | Description    |
|-------|-------------|----------------|
| A     | 90 – 100    | Excellent       |
| B     | 80 – 89     | Good            |
| C     | 70 – 79     | Average         |
| D     | 50 – 69     | Below Average   |
| E     | 35 – 49     | Poor            |
| F     | Below 35    | Fail            |

> A student **passes** only if every subject mark is **35 or above**.

---

## Academic Support Criteria

A student is flagged for support if **any** of the following apply:
- Failed one or more subjects (mark < 35)
- Attendance below 75%
- Average marks below 50
- Assignment score below 40

Thresholds are configurable on the **Students Needing Support** page.

> These are **suggestions for teacher review**, not definitive judgments about a student's ability.

---

## Technologies Used

| Library      | Purpose                        |
|--------------|-------------------------------|
| Streamlit    | Web application framework      |
| Pandas       | Data manipulation              |
| NumPy        | Numerical calculations         |
| Plotly       | Interactive visualizations     |
| Matplotlib   | Supporting analysis charts     |
| Seaborn      | Statistical visualization      |
| SciPy        | Trend lines (OLS regression)   |

---

## Troubleshooting

**`ModuleNotFoundError`** — Run `pip install -r requirements.txt` again and ensure your virtual environment is activated.

**`streamlit: command not found`** — Use `python -m streamlit run app.py` instead.

**App opens but shows blank page** — Click "Load Sample Data" in the sidebar first.

**Upload fails** — Check that your CSV column names exactly match the required format (case-sensitive).

---

## License

This project is free to use for educational purposes.
