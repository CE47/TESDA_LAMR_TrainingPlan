# TESDA LAMR and Training Plan Generators

Created by Gerard Nathaniel Ngo.

Web pages that create the daily Learners' Achievement Monitoring Report (LAMR, `.docx`) and the Training Plan (`.xlsx`) for TESDA qualifications. Each generator is plain HTML, CSS and JavaScript and runs in the browser. Nothing you enter is uploaded.

## Use

Open the landing page: https://ce47.github.io/TESDA_LAMR_TrainingPlan/ and pick your qualification, or go straight to a generator:

| Qualification | Hours | Generator |
|---|---|---|
| Generative Artificial Intelligence Level III | 40 | https://ce47.github.io/TESDA_LAMR_TrainingPlan/GenerativeAI/ |
| Cyber Risk Assessment Level III | 84 | https://ce47.github.io/TESDA_LAMR_TrainingPlan/CyberRiskAssessment/ |
| Artificial Intelligence (AI) Prompting for Automation Level III | 90 | https://ce47.github.io/TESDA_LAMR_TrainingPlan/AIPromptingForAutomation/ |
| Cyber Threat Intelligence Analysis Level III | 92 | https://ce47.github.io/TESDA_LAMR_TrainingPlan/CTIA/ |
| Data Collection and Annotation Level II | 110 | https://ce47.github.io/TESDA_LAMR_TrainingPlan/DataCollectionAndAnnotation/ |
| Machine Learning Model Development Level III | 114 | https://ce47.github.io/TESDA_LAMR_TrainingPlan/MachineLearningModelDevelopment/ |

In a generator:

1. Fill in the batch details: TVI, program, RQM No., batch number, trainer, checked by, approved by (LAMR) and approved by (Training Plan).
2. Enter the schedule, one row per meeting day (date, start, end, type), or paste lines such as `Dec 16, 2026 - 6:00 PM - 10:00 PM - Online`.
3. Add the students (up to 25) and mark each Competent or Not Competent.
4. Click **Generate**, then **Download all (ZIP)**. The ZIP has one LAMR file per meeting plus the Training Plan.

Training hours for a day are end minus start, minus 1 hour when the span is longer than 5 hours. A schedule shorter than the course hours still generates, with a warning. Meetings after the course hours are complete get no LAMR.
