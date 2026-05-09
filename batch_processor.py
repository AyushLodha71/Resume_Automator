#!/usr/bin/env python3
"""
Batch Job Processor
By: Ayush Lodha
Reads job descriptions from .txt files in the jobs/ folder,
scores each one, and generates resumes for those above threshold.
Calls resume_generator.py for all core functionality.
"""

import os
import sys
import time

# ── Import from resume_generator ──
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from resume_generator import (
    setup_gemini,
    scrape_job,
    score_job,
    generate_resume_content,
    build_resume_docx,
    generate_filename,
    print_score_report,
    SCORE_THRESHOLD,
    OUTPUT_DIR,
    GEMINI_API_KEY
)

# ── Configuration ──
JOBS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "jobs")

def read_job_files():
    """Read all .txt files from the jobs/ directory"""
    if not os.path.exists(JOBS_DIR):
        os.makedirs(JOBS_DIR)
        print(f"\n📁 Created jobs/ folder at: {JOBS_DIR}")
        print("   Drop your job description .txt files there and run again.")
        return []

    files = [f for f in os.listdir(JOBS_DIR) if f.endswith(".txt")]
    if not files:
        print(f"\n⚠️  No .txt files found in: {JOBS_DIR}")
        print("   Add job description text files and run again.")
        return []

    return sorted(files)

def process_job_file(model, filepath, filename):
    """Process a single job description file"""
    print(f"\n{'─'*55}")
    print(f"📄 Processing: {filename}")
    print(f"{'─'*55}")

    try:
        with open(filepath, "r", encoding="utf-8") as f:
            job_text = f.read().strip()

        if not job_text:
            print(f"⚠️  File is empty — skipping")
            return None

        if len(job_text) > 4000:
            job_text = job_text[:4000] + "...[truncated]"

        # Score the job
        score_data = score_job(model, job_text)
        score = score_data.get("score", 0)

        # Print analysis
        print_score_report(score_data, score)

        # Generate resume if above threshold
        if score >= SCORE_THRESHOLD:
            resume_data = generate_resume_content(model, job_text, score_data)
            filename_out = generate_filename(score_data, score)
            output_path = os.path.join(OUTPUT_DIR, filename_out)
            os.makedirs(OUTPUT_DIR, exist_ok=True)
            build_resume_docx(resume_data, output_path)
            print(f"\n✅ Resume saved to:")
            print(f"   {output_path}")
            return {"file": filename, "score": score, "output": filename_out, "status": "generated"}
        else:
            print(f"\n⏭️  Score {score}/10 is below threshold ({SCORE_THRESHOLD}/10) — skipping.")
            return {"file": filename, "score": score, "output": None, "status": "skipped"}

    except Exception as e:
        print(f"\n❌ Error processing {filename}: {e}")
        return {"file": filename, "score": 0, "output": None, "status": "error"}

def print_summary(results):
    """Print a summary of all processed jobs"""
    print(f"\n{'='*55}")
    print(f"  BATCH PROCESSING SUMMARY")
    print(f"{'='*55}")

    generated = [r for r in results if r["status"] == "generated"]
    skipped   = [r for r in results if r["status"] == "skipped"]
    errors    = [r for r in results if r["status"] == "error"]

    print(f"  Total processed : {len(results)}")
    print(f"  Resumes created : {len(generated)}")
    print(f"  Below threshold : {len(skipped)}")
    print(f"  Errors          : {len(errors)}")
    print(f"{'─'*55}")

    if generated:
        print(f"\n  ✅ RESUMES GENERATED:")
        for r in generated:
            print(f"     [{r['score']}/10] {r['file']} → {r['output']}")

    if skipped:
        print(f"\n  ⏭️  SKIPPED (below threshold):")
        for r in skipped:
            print(f"     [{r['score']}/10] {r['file']}")

    if errors:
        print(f"\n  ❌ ERRORS:")
        for r in errors:
            print(f"     {r['file']}")

    print(f"\n{'='*55}")
    print(f"  Resumes saved to: {OUTPUT_DIR}")
    print(f"{'='*55}\n")

def main():
    print("\n" + "="*55)
    print("  AYUSH LODHA — BATCH JOB PROCESSOR")
    print("  Powered by Gemini 2.5 Flash")
    print("="*55)

    # Check API key
    if GEMINI_API_KEY == "YOUR_GEMINI_API_KEY_HERE":
        print("\n❌ Please add your Gemini API key to resume_generator.py first!")
        sys.exit(1)

    # Read job files
    job_files = read_job_files()
    if not job_files:
        sys.exit(0)

    print(f"\n📂 Found {len(job_files)} job file(s) in jobs/ folder:")
    for f in job_files:
        print(f"   • {f}")

    print(f"\n⚠️  This will use {len(job_files) * 2} API calls")
    print(f"   (2 per job: 1 for scoring + 1 for resume generation if above threshold)")
    confirm = input("\nProceed? (y/n): ").strip().lower()
    if confirm != 'y':
        print("Cancelled.")
        sys.exit(0)

    # Setup Gemini
    model = setup_gemini()
    results = []

    for i, filename in enumerate(job_files):
        filepath = os.path.join(JOBS_DIR, filename)
        result = process_job_file(model, filepath, filename)
        if result:
            results.append(result)

        # Rate limit protection — wait between files
        if i < len(job_files) - 1:
            print(f"\n⏳ Waiting 3 seconds before next job (rate limit protection)...")
            time.sleep(3)

    # Print summary
    if results:
        print_summary(results)

if __name__ == "__main__":
    main()
