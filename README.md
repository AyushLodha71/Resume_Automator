# AutoResume — AI-Powered Job Application Pipeline

An automated job application pipeline that scrapes job postings, scores candidate fit using **Gemini 2.5 Flash**, and generates tailored one-page resumes as `.docx` files — automatically saved and organized by company, role, date, and score.

Built as a personal productivity tool to eliminate hours of manual resume tailoring per application.

---

## Features

- **Job scraping** — paste any job posting URL and the pipeline fetches and cleans the content automatically
- **AI fit scoring** — Gemini 2.5 Flash scores your fit (1–10) with strengths, gaps, and a recommendation
- **Threshold filtering** — only generates a resume if score meets your minimum (default: 7/10)
- **Tailored resume generation** — selects the most relevant projects, rewrites bullets, and adjusts skills for each specific role
- **Smart page fitting** — dynamically adjusts spacing based on content volume to approximate 1 page
- **Auto-organized output** — files named `YourName_Company_Role_Date_ScoreX.docx` saved to a dedicated folder
- **Batch mode** — drop multiple `.txt` job descriptions into a folder and process them all in one run

---

## Project Structure

```
AutoResume/
├── resume_generator.py     # Core pipeline — scraping, scoring, resume generation
├── batch_processor.py      # Batch mode — process multiple job descriptions at once
├── jobs/                   # Drop .txt job description files here for batch processing
├── .env.example            # Example environment file for API key
├── .gitignore
└── README.md
```

---

## Setup

### 1. Clone the repository
```bash
git clone https://github.com/your-username/AutoResume.git
cd AutoResume
```

### 2. Install dependencies
```bash
pip3 install google-genai python-docx requests beautifulsoup4
```

### 3. Get a Gemini API key
- Go to [aistudio.google.com](https://aistudio.google.com)
- Sign in with your Google account
- Click **Get API Key** → **Create API key**
- Copy the key

### 4. Configure your profile
Open `resume_generator.py` and:
- Replace `YOUR_GEMINI_API_KEY_HERE` with your Gemini API key
- Fill in `CANDIDATE_PROFILE` with your own education, experience, projects, and skills
- Update the hardcoded name and contact info in the `build_resume_docx` function

### 5. Set your output directory
```python
OUTPUT_DIR = os.path.expanduser("~/Desktop/Resume/Automated")
```
Change this to wherever you want resumes saved.

---

## Usage

### Single job mode
```bash
python3 resume_generator.py
```
Paste a job URL when prompted. The pipeline will:
1. Scrape the job posting
2. Score your fit and print the analysis
3. Generate a tailored resume if score ≥ threshold
4. Save the `.docx` file automatically

### Batch mode
1. Create a `jobs/` folder in the same directory as the scripts
2. Add `.txt` files containing job descriptions (one per file)
3. Run:
```bash
python3 batch_processor.py
```
The pipeline processes all files, shows a summary, and saves resumes for qualifying jobs.

---

## Configuration

| Variable | Location | Description |
|----------|----------|-------------|
| `GEMINI_API_KEY` | `resume_generator.py` | Your Gemini API key |
| `SCORE_THRESHOLD` | `resume_generator.py` | Minimum score to generate resume (default: 7) |
| `OUTPUT_DIR` | `resume_generator.py` | Where resumes are saved |
| `JOBS_DIR` | `batch_processor.py` | Where batch `.txt` files are read from |

---

## Rate Limits

Gemini API free tier allows **~20 requests/day**. Each resume run uses:
- 1 call for scoring
- 1 call for resume generation (if above threshold)

So approximately **10 applications per day** on the free tier. The batch processor includes a 3-second delay between jobs to avoid rate limit errors.

---

## Tech Stack

- **Python 3.12+**
- **Google Gemini 2.5 Flash** — scoring and resume generation
- **BeautifulSoup4** — job posting scraping
- **python-docx** — `.docx` resume generation
- **Requests** — HTTP fetching

---

## Notes

- Some job boards (Workday, Greenhouse, LinkedIn) block scrapers. If scraping fails, the tool falls back to manual paste mode
- The resume generator never invents or exaggerates experience — it only uses what's in your profile
- Company names are never inserted into bullet points — resumes stay generic and professional

---

## License

MIT License — free to use, modify, and distribute.
