# W3Schools to DOCX

A Python script that scrapes the **text and images** of a [W3Schools](https://www.w3schools.com/) tutorial page and saves them as an editable **Microsoft Word (`.docx`)** document. It can convert a single page, a list of pages, or an **entire tutorial** (from the intro to the last lesson) into one file.

Useful for making offline study notes, reviewers, and printable lesson materials.

> **Educational purpose only.** This project is a learning exercise and is meant for personal study. See the [Disclaimer](#disclaimer) below.

---

## Why I made this

I'm a Computer Science student majoring in Data Mining at the College of Computing Studies, Information and Communication Technology (CCSICT), Isabela State University, and honestly, a lazy one. Every time I needed to study a W3Schools lesson, I had to open the website again, click through the pages one by one, and scroll up and down just to find what I was reading. Doing that over and over got tiring.

Then I thought: *why don't I just scrape the whole tutorial once, put it in a document, and print it myself?*

So I built this. Now I run one command, get a single Word file with every lesson in order, and I can print it, study it offline, highlight it, and write notes on it without opening the site again and again.

Lazy? Maybe. But it also made me practice web scraping and document generation in Python. Collecting and cleaning raw data from the web is the first step of any data mining workflow, so for a Data Mining major it ended up being productive laziness.

---

## Features

- Scrapes lesson **text**, **headings**, **lists**, **tables**, and **images**
- Keeps inline formatting (bold, italic, inline code)
- Code examples are placed in shaded **Consolas** code blocks
- Removes the sidebar, ads and ad images, navigation bars, logos and icons, "Try it Yourself" buttons and text, and the "Related Pages" section at the end of each lesson
- **`--all` mode:** reads the tutorial's left menu and scrapes every lesson in order into one document
- Adds a title page for each new section of the tutorial (for example *DS Math*, *DS Statistics*)
- Interactive mode: just run the file and it asks for the link
- Polite crawling with a delay between pages

---

## Requirements

- Python 3.8 or newer
- The following libraries:

```bash
pip install requests beautifulsoup4 python-docx pillow
```

If `pip` is not recognized, use:

```bash
python -m pip install requests beautifulsoup4 python-docx pillow
```

---

## Usage

### 1. Convert a single page

```bash
python w3schools_to_docx.py https://www.w3schools.com/python/python_intro.asp
```

Output: `python_python_intro.docx`

### 2. Convert a whole tutorial

Give the first page of a tutorial and add `--all`:

```bash
python w3schools_to_docx.py https://www.w3schools.com/datascience/default.asp --all
```

Output: `w3schools_datascience_full.docx`

The script reads the left sidebar menu, collects every lesson page in order, and scrapes them into one document.

### 3. Convert several specific pages

```bash
python w3schools_to_docx.py URL1 URL2 URL3 -o my_notes.docx
```

### 4. Interactive mode

Run the script without arguments (or press the **Run** button in your editor):

```bash
python w3schools_to_docx.py
```

It will ask for:

```
URL: https://www.w3schools.com/datascience/default.asp
Scrape the WHOLE tutorial, intro to last page? (Y/n):
Output file name (press Enter for default):
Include images? (Y/n):
```

---

## Options

| Option | Description |
|---|---|
| `urls` | One or more W3Schools page URLs |
| `-o`, `--output` | Output file name (default is generated from the URL) |
| `--all` | Scrape the **whole tutorial** by following the left sidebar menu |
| `--no-images` | Text only. Skips downloading images (faster, smaller file) |
| `--delay SECONDS` | Wait time between pages (default `1.0`) |
| `-h`, `--help` | Show help |

---

## How `--all` works

1. Opens the page you gave and reads the left sidebar menu.
2. Collects the lesson links that belong to the **same tutorial** (it will not wander into other tutorials).
3. Skips interactive pages such as Exercises, Quiz, Syllabus, Study Plan, and Certificate.
4. Scrapes each lesson in menu order, starting every lesson on a new page.
5. Inserts a title page whenever a new menu section begins.

Example menu that gets converted (Data Science tutorial):

```
Data Science      DS HOME, DS Introduction, DS What is Data, ...
DS Math           DS Linear Functions, DS Plotting Functions, ...
DS Statistics     Stat Introduction, Stat Percentiles, ...
DS Advanced       DS Linear Regression, DS Regression Table, ...
```

---

## Project structure

```
.
├── w3schools_to_docx.py   # the scraper
└── README.md
```

---

## Troubleshooting

| Problem | Fix |
|---|---|
| `ModuleNotFoundError: No module named 'requests'` | Install the libraries with `python -m pip install requests beautifulsoup4 python-docx pillow`. In VS Code, make sure the selected interpreter is the same Python you installed them to (`Ctrl+Shift+P` → **Python: Select Interpreter**). |
| `error: the following arguments are required: urls` | Older version of the script. Update to the latest file, or pass a link: `python w3schools_to_docx.py <URL>`. |
| `'python' is not recognized` | Try `py` instead of `python`. On Windows, reinstall Python and tick **Add Python to PATH**. |
| `403` or connection errors | The site may be rate limiting you. Wait a bit, then try again, or increase `--delay`. |
| An image is missing | SVG images are skipped because `python-docx` cannot embed SVG. |
| `--all` finds only 1 page | The page you gave has no sidebar menu. Use the first page of the tutorial (usually `default.asp`). |

---

## Limitations

- **SVG images are not included.** Word documents created with `python-docx` support only raster images (PNG, JPG, GIF, and similar).
- Interactive features (the "Try it Yourself" editor, quizzes, exercises) are not captured.
- The scraper depends on W3Schools' current HTML layout. If the site changes its structure, the script may need updating.
- Page numbers in a Word Table of Contents are not generated by this script.

---

## Disclaimer

**This project is for educational purposes only.** It was made as a learning project to practice web scraping and document generation with Python, and to create personal offline study notes. It is not intended for commercial use.

W3Schools content is copyrighted by Refsnes Data. Please read and follow the [W3Schools Terms of Use](https://www.w3schools.com/about/about_copyright.asp), do not republish or redistribute the scraped material, and keep the delay between requests reasonable so you do not overload their servers.

This project is not affiliated with or endorsed by W3Schools.

---

## License

This project's code is released under the [MIT License](LICENSE).

The license covers the **script only**. The scraped W3Schools content remains the property of its owner and is not covered by this license.
