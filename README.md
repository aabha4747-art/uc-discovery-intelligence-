# UC Discovery Intelligence

**AI-powered customer discovery and retention research workspace**

An evidence-grounded product discovery engine built for the NextLeap product management project, exploring opportunities to improve Urban Company's 90-day repeat booking retention.

![Python](https://img.shields.io/badge/Python-3776AB?logo=python&logoColor=white) ![Streamlit](https://img.shields.io/badge/Streamlit-FF4B4B?logo=streamlit&logoColor=white) ![Gemini](https://img.shields.io/badge/AI-Gemini-6941C6) ![Status](https://img.shields.io/badge/Status-Research%20prototype-orange)

## Problem statement

How might Urban Company increase the proportion of customers who complete another qualifying service booking within 90 days of an eligible completed booking?

A satisfied customer does not necessarily have another service need. Customers may also choose local providers, household help or DIY alternatives. This project investigates those decision points before proposing solutions.

## Research objectives

- Understand post-service expectations, demand triggers and repeat booking behaviour.
- Identify recoverable friction and distinguish it from natural demand constraints.
- Explore differences across service categories and identify missing segmentation evidence.
- Prioritise testable customer problems using traceable evidence.
- Evaluate AI classifications and preserve a separate human review trail.

## Research knowledge base

| Research component | Volume |
|---|---:|
| Survey responses | 20 |
| Interview summaries | 3 |
| WhatsApp feedback summary | 1 |
| Reported public feedback corpus | 79 |
| Consolidated master evidence observations | 52 |
| Baseline AI output records | 50 |
| Golden Set reference items | 20 |
| Documented AI issues | 12 |
| Opportunity areas | 12 |

These counts represent different units and must not be added together as unique customers. The public corpus is represented through aggregate research and selected summaries, not 79 independently available raw records. One unconfirmed interview observation is retained for audit purposes, not opportunity scoring.

## Application features

| Module | Purpose |
|---|---|
| Overview Dashboard | Research coverage and key indicators |
| Research Upload | Import research material and replace the structured knowledge base |
| Source Library | Inspect source provenance and limitations |
| Evidence Explorer | Search, filter and export evidence |
| AI Classification | Classify evidence using a structured taxonomy |
| Pattern Discovery | Explore recurring themes and customer needs |
| Ask AI | Retrieve evidence and generate citation-validated research answers |
| Customer Segmentation | Compare observed service usage and repeat responses |
| Retention Opportunity Tree | Decompose repeat booking into customer decision points |
| Opportunity Matrix | Rank problems using adjustable scoring scenarios |
| Research Strategy | Inspect supporting evidence, counterevidence and validation plans |
| Golden Set Evaluation | Compare baseline AI output with reference annotations |
| Human Review | Record reviewer decisions and rationales separately |
| AI Error Log | Inspect failures, proposed corrections and regression checks |
| Export Centre | Export research data, comparisons and audit records |
| Engine Settings | Configure Gemini, test connectivity and manage session settings |

## How the engine works

```mermaid
flowchart TD
    A[Research sources] --> B[Structured Excel knowledge base]
    B --> C[Master evidence and provenance]
    C --> D[AI classification]
    D --> E[Pattern discovery]
    C --> F[Evidence retrieval]
    F --> G[Gemini research answers]
    G --> H[Citation ID validation]
    D --> I[Golden Set comparison]
    I --> J[Human review and error log]
    E --> K[Opportunity tree and prioritisation]
    J --> L[Corrective rules and regression testing]
    K --> M[Research strategy and exports]
```

The engine uses a structured classification codebook, keyword-based evidence retrieval and Gemini-generated JSON responses. Citation validation rejects evidence IDs that were not retrieved. ID validation establishes provenance, not automatic proof that every claim is semantically supported. Human review remains necessary.

## Research findings

| Opportunity | Balanced priority score |
|---|---:|
| Service quality consistency | 88/100 |
| Service availability and scheduling | 88/100 |
| Established alternative providers | 86/100 |

Scores are analyst prioritisation judgments, not measured retention uplift. Quality consistency and availability are tied under the balanced scenario.

Home cleaning has the strongest survey coverage (13 of 20 respondents). Recurring beauty and grooming is an exploratory segment based on a plausible repeat-demand cadence. Bengaluru is a proposed validation market, not a proven largest opportunity.

## North Star metric

**90-day qualifying repeat booking retention** = unique eligible anchor customers with a subsequent qualifying completed booking within 90 days / unique eligible anchor customers.

The proposed measurement uses mature cohorts and excludes non-qualifying redos, warranty claims and refunded bookings. Verified transaction-level cohort retention is unavailable; survey responses are not a substitute for the company metric.

## AI evaluation and human oversight

| Baseline evaluation | Result |
|---|---:|
| Reference items | 20 |
| Fields compared per item | 8 |
| Evaluable comparisons | 160 |
| Matches | 138 |
| Mismatches | 22 |
| Reference agreement | 86.25% |

The reference annotations are AI-assisted and have not been independently verified as human ground truth. The agreement figure is not validated model accuracy.

Examples of documented baseline failures include confusing lifetime bookings with 90-day repeat behaviour, treating an immature cohort as non-repeat, and overlooking contradictory survey responses. Corrective V1.1 rules are proposed; a fresh run and independent review are required before claiming improvement.

## Technology stack

Python, Streamlit, Pandas, Plotly, OpenPyXL, SQLite, Pydantic and Google Gemini API. The interface uses custom CSS. SQLite is session-local and in-memory in the current application; export review records before ending a session.

## Run locally

1. Clone this repository using its GitHub clone URL and open the project folder in a terminal.
2. Create a virtual environment:

   ```bash
   python -m venv .venv
   ```

3. Activate it on Windows PowerShell:

   ```powershell
   .\.venv\Scripts\Activate.ps1
   ```

   On macOS or Linux:

   ```bash
   source .venv/bin/activate
   ```

4. Install dependencies and start the application:

   ```bash
   pip install -r requirements.txt
   streamlit run app.py
   ```

5. Place an authorised, sanitised 12-sheet research workbook at `data/knowledge_base.xlsx`, or upload it through the sidebar. The workbook is required for the research views.
6. Open Engine Settings, enter your Gemini API key and a model available to your account, save the configuration and test the connection. Live AI features require a valid key; existing research can be explored without one.

Alternatively, configure the key locally in `.streamlit/secrets.toml`:

```toml
GEMINI_API_KEY = "your_api_key_here"
```

Never commit this secrets file or real API keys. Only authorise sending research evidence to Gemini when you have permission to share it.

## Core project structure

```text
.
├── app.py
├── requirements.txt
├── README.md
├── services/
│   ├── ai.py
│   └── store.py
├── assets/
│   └── styles.css
├── data/
│   └── knowledge_base.xlsx  # local or sanitised demo data
└── .streamlit/
    └── secrets.toml        # local only; never commit
```

## Limitations and next steps

- Small, non-representative survey sample and public complaint-selection bias.
- Silent churn and actual transaction-level retention are not observable in the current dataset.
- City, household and acquisition-channel coverage is insufficient for reliable segment comparisons.
- Public feedback summaries and primary research may have incomplete provenance or respondent overlap.
- Independent Golden Set review, V1.1 regression evaluation and final live AI testing remain pending.
- The application is a research prototype, not a production retention prediction system.

## Privacy and disclaimer

Keep raw participant information, contact details, private transcripts, database backups and API credentials outside public version control. Publish only research material that is authorised and appropriately anonymised.

This is an independent educational product management project developed for NextLeap. It is not affiliated with or endorsed by Urban Company and does not use verified internal Urban Company transaction data.
