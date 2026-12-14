# LAMR and Training Plan Generator

Created by Gerard Nathaniel Ngo.

A web page that creates the daily Learners' Achievement Monitoring Report (LAMR, `.docx`) and the Training Plan (`.xlsx`) for the CTIA Level III batches. It is plain HTML, CSS and JavaScript. Everything runs in your browser and nothing is uploaded.

## Use

Open the GitHub Pages site: https://ce47.github.io/TESDA_LAMR_TrainingPlan/

1. Fill in the batch details: TVI, program, RQM No., batch number, trainer, checked by, approved by (LAMR) and approved by (Training Plan).
2. Enter the schedule, one row per meeting day: date, start, end and type (F2F, Online, Blended or Distance). You can also paste lines such as `Dec 16, 2026 - 6:00 PM - 10:00 PM - Online`.
3. Add the students (up to 25) and mark each Competent or Not Competent.
4. Click **Generate** to preview which learning outcomes fall on which day, then **Download all (ZIP)**.

The ZIP has one LAMR file per meeting plus the Training Plan. Use **Save roster.xlsx** to keep your entries in a file and **Load roster.xlsx** to bring them back later. The form also remembers your entries in this browser.

Training hours for a day are end minus start, minus 1 hour when the span is longer than 5 hours. The course needs 92 hours. A shorter schedule still generates, with a warning. Meetings after the 92 hours are complete get no LAMR.