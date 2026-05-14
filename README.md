# AutoWord - Word Table Automation 

A Python automation utility built to eliminate repetitive manual document formatting work.

This project converts raw abbreviation data into a structured Microsoft Word table automatically. Instead of manually creating tables and entering abbreviations one by one, the script processes the data and generates a formatted `.docx` file in seconds.

The utility was created to automate a repetitive data-entry workflow that previously took 30–45 minutes manually.

---

## Problem Statement

The original workflow involved:
- manually creating Word tables
- adding rows repeatedly
- entering abbreviations and full forms manually
- formatting table borders every time

This process was repetitive, time-consuming, and inefficient.

To solve this problem, I built a Python script that:
- parses abbreviation data automatically
- creates Word tables dynamically
- applies table borders
- generates a ready-to-use Word document instantly

---

## Features

- Automatic Word table generation
- Dynamic row creation
- Converts raw text into structured key-value pairs
- Automatic border formatting
- Reduces repetitive manual work
- Generates `.docx` output automatically
- Handles large abbreviation datasets efficiently

---

## Tech Stack

| Technology | Purpose |
|------------|----------|
| Python | Core Programming |
| python-docx | Word Document Generation |

---

## Project Structure

```bash
word-table-automation/
│
├── app.py
├── data.py
└── README.md
```

---

## How It Works

The script follows these steps:

1. Reads raw abbreviation data from `data.py`
2. Splits the text into key-value pairs
3. Converts data into a dictionary
4. Creates a Word document dynamically
5. Generates a table with rows based on data size
6. Applies borders automatically
7. Saves the final Word file to desktop


## Running The Project

### Install Dependencies

```bash
pip install python-docx
```

### Add Data

Open `data.py` and add abbreviation data:

```python
data = """
ACE III - Addenbrooke's Cognitive Examination III
ADL - Activities of Daily Living
CBT - Cognitive Behavioural Therapy
"""
```

### Run Script

```bash
python app.py
```

---

## Output

After running the script:

- A Word document named `output.docx` will automatically be created on the desktop.
- The document will contain:
  - formatted table
  - two columns
  - dynamic rows
  - table borders

---

## Screenshots

### Input Data
<img width="845" height="289" alt="image" src="https://github.com/user-attachments/assets/fb82ecea-b06a-403e-8cce-2282aeda6338" />

### Generated Word Table
<img width="809" height="593" alt="image" src="https://github.com/user-attachments/assets/58fd2c29-7e24-451f-b321-5df185795633" />


---

## Engineering Focus

The main focus of this project was workflow automation and reducing repetitive manual effort using Python.

Key engineering concepts used:
- text parsing
- dictionary creation
- dynamic table generation
- Word document automation
- reusable scripting

---

## Impact

This automation reduced a repetitive 30–45 minute manual task into a process that completes within seconds.



## What I Learned

Through this project, I gained experience with:
- Python scripting
- File automation
- Word document generation
- Data parsing
- Workflow optimization
- Automating repetitive business tasks
