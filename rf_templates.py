"""ResearchFlow Office — Item 20: Templates (rf_templates.py).

Starter templates for the Office app: proposal, screener, discussion
guide, report decks, the employee-persona analysis starter, plus
survey questionnaire, recruitment form, codebook and quotation.

Rules (from the approved spec + expert rules):
- Structure only — every template holds section titles + short guidance
  lines, NEVER filled content, client numbers or copied wording.
- Project-agnostic — counts, groups, departments, rating items and
  colours come from ``project_config`` when supplied, never hard-coded
  per client. Anything sample is labelled SAMPLE or left blank.
- Screener: few = 10-15 questions, many = 30-40. No fixed small-number cap.
- Evidence rule: findings need n=X of Y + verbatim quote + source;
  numbers come from Python counting, never from AI text.
- Stdlib only. No AI calls. This module never writes files.
- Apply: ``apply_template(template_id, step_state)`` fills a chosen
  starter's section structure into a step's stored-data dict and
  reports exactly what was filled vs skipped. It never overwrites
  user-filled data (see the Apply section below). The app.py caller
  saves the returned dict with the step's existing save_* helper.
- The menu/tab wiring lives in rf_office.py (SM.Consultant); see
  APP_PY_NEED at the bottom for the app.py hook.
"""

# ---------------------------------------------------------------------------
# Template catalogue
# Each template: id, name, name_my (Burmese label), kind, description,
# sections: [{title, guidance, minutes?}]. "guidance" tells the researcher
# what to put there — it is not content.
# ---------------------------------------------------------------------------

TEMPLATES = {
    # --- 1. Proposal starter ---------------------------------------------
    "proposal-starter": {
        "id": "proposal-starter",
        "name": "Proposal starter",
        "name_my": "Proposal စတင်",
        "kind": "proposal",
        "description": (
            "Client proposal skeleton: background, objectives, method, "
            "sample plan with planned-vs-achieved fields, timeline and "
            "deliverables. Numbers stay blank until agreed with the client."
        ),
        "sections": [
            {"title": "Background & context",
             "guidance": "Client situation in 3-5 lines. What decision will this research support?"},
            {"title": "Objectives",
             "guidance": "Business objective, then research objectives. Each objective must be answerable by the method below."},
            {"title": "Method",
             "guidance": "Qual / Quant / mixed. FGD, IDI, survey, shop-along — name the method and why it fits the objective."},
            {"title": "Target & sample plan",
             "guidance": "Target definition (who, age, behaviour). Planned N, groups, locations, quota table. Keep planned AND achieved columns — achieved is filled after fieldwork, never before."},
            {"title": "Fieldwork plan",
             "guidance": "Where, when, how long, moderator/interviewer, language, recording. Training + mock interview before collection."},
            {"title": "Analysis & deliverables",
             "guidance": "What the client gets (e.g. Word + Excel first, PowerPoint at the end). Deliverable varies by client — agree it here, do not jump straight to a full report."},
            {"title": "Timeline",
             "guidance": "Briefing → design → fieldwork → analysis → report. One line per step with dates."},
            {"title": "Quotation",
             "guidance": "Cost table. Internal interviewer rates never go in the client proposal."},
        ],
    },

    # --- 2. Screener starter ---------------------------------------------
    "screener-starter": {
        "id": "screener-starter",
        "name": "Screener starter",
        "name_my": "Screener စတင်",
        "kind": "screener",
        "description": (
            "Screening questionnaire structure. Screener FIRST, then the "
            "discussion guide. Few respondents: 10-15 questions. Many: "
            "30-40. Sample structure only — write fresh questions per "
            "brief, objectives and target."
        ),
        "sections": [
            {"title": "Introduction & consent",
             "guidance": "Who you are, why you are calling, how long it takes, consent to proceed."},
            {"title": "Category screening",
             "guidance": "Usage / purchase in the category. Disqualify non-users here."},
            {"title": "Brand screening",
             "guidance": "Brands used / aware of. Keep brand list from the brief, not from memory."},
            {"title": "Demographics & profile",
             "guidance": "Age, gender, location, SEC / income band, household — only what the quota needs."},
            {"title": "Behaviour & frequency",
             "guidance": "How often, how much, where bought. This is what the quota is checked against."},
            {"title": "Recruitment & quota check",
             "guidance": "Planned vs achieved quota table. Invite, confirm date/time, remind."},
            {"title": "Closing",
             "guidance": "Thank, confirm, incentive if agreed. Never promise what the proposal did not agree."},
        ],
        "screener_note": "Question count: few = 10-15, many = 30-40. No fixed cap.",
    },

    # --- 3a. Discussion guide — FGD --------------------------------------
    "discussion-guide-fgd": {
        "id": "discussion-guide-fgd",
        "name": "Discussion guide — FGD (120 min)",
        "name_my": "Discussion Guide — FGD (၁၂၀ မိနစ်)",
        "kind": "guide",
        "description": (
            "Focus-group discussion guide, 120 minutes. Pre-read before "
            "writing: client email/notes/call, brief, proposal, "
            "quotation, objectives, outcome, research design, sample "
            "and target."
        ),
        "sections": [
            {"title": "Pre-read checklist",
             "guidance": "Client email, notes, call record, brief, proposal, quotation, objectives, desired outcome, design, sample structure, target (age, lifestyle, interest). Do not start writing before this is read.",
             "minutes": 0},
            {"title": "Introduction & warm-up",
             "guidance": "Moderator intro, rules, consent to record, first-name introductions.",
             "minutes": 10},
            {"title": "Category & usage",
             "guidance": "How they use the category today, occasions, habits.",
             "minutes": 20},
            {"title": "Brand & perceptions",
             "guidance": "Brands known, used, liked / disliked and why. Keep probing for reasons, not just names.",
             "minutes": 25},
            {"title": "Needs, pains & motivations",
             "guidance": "Unmet needs, frustrations, what would make life easier. This feeds the persona dimensions.",
             "minutes": 25},
            {"title": "Concepts / stimuli (if any)",
             "guidance": "Show concept, product or pack. First reaction, then pros / cons, then purchase intent.",
             "minutes": 25},
            {"title": "Closing & summary",
             "guidance": "Recap the main points back to the group, ask what was missed, thank and close.",
             "minutes": 15},
        ],
    },

    # --- 3b. Discussion guide — IDI --------------------------------------
    "discussion-guide-idi": {
        "id": "discussion-guide-idi",
        "name": "Discussion guide — IDI (60 min)",
        "name_my": "Discussion Guide — IDI (၆၀ မိနစ်)",
        "kind": "guide",
        "description": (
            "In-depth interview guide, 60 minutes. One respondent, "
            "deeper probing than a group allows. Same pre-read as FGD."
        ),
        "sections": [
            {"title": "Pre-read checklist",
             "guidance": "Client email, notes, call record, brief, proposal, quotation, objectives, desired outcome, design, sample structure, target.",
             "minutes": 0},
            {"title": "Introduction & warm-up",
             "guidance": "Intro, consent to record, life context in a few lines.",
             "minutes": 5},
            {"title": "Category & usage journey",
             "guidance": "First use, how it changed, current routine, occasions.",
             "minutes": 15},
            {"title": "Brand & choice",
             "guidance": "Why this brand, what would switch them, price and trade-offs.",
             "minutes": 15},
            {"title": "Needs, pains & motivations",
             "guidance": "Deep dive on one or two pains. Ask for a real story, not an opinion.",
             "minutes": 15},
            {"title": "Closing & summary",
             "guidance": "Recap, anything missed, thank and close.",
             "minutes": 10},
        ],
    },

    # --- 4. Report starters ----------------------------------------------
    # Slide/section order follows report-style-spec-2026-12-09.md (v2.9).
    # Every content slide: headline = conclusion, base (N=...) printed,
    # question code + wording printed, numbers from Python counting only.
    "report-employee-personas": {
        "id": "report-employee-personas",
        "name": "Report — Employee Personas",
        "name_my": "Report — Employee Personas",
        "kind": "report",
        "description": (
            "Employee / values report (52-slide shape): persona cards, "
            "EVP gap, ratings, framework matrix, staged recommendations. "
            "Counts and groups come from the project config + audit — "
            "never hard-coded."
        ),
        "sections": [
            {"title": "Cover", "guidance": "Project title, client, date. Dark-green cover, gold accent."},
            {"title": "Agenda", "guidance": "Sections in order, one line each."},
            {"title": "Overview & objective", "guidance": "Why this study, what decision it supports."},
            {"title": "Scope & quota", "guidance": "Groups, planned vs achieved N, departments. Base stated truthfully."},
            {"title": "Findings summary", "guidance": "KEY TAKEAWAY bar + 3 hero numbers (mean / Top-Box / n)."},
            {"title": "Culture, values, motivations, challenges", "guidance": "One theme per slide, n=X of Y + verbatim quote + source."},
            {"title": "Key questions — root causes & impact", "guidance": "Each key question: root causes, then impact. Evidence on every claim."},
            {"title": "Persona cards (one per persona)", "guidance": "Persona name + motive, size n of N, ratings, quote. One primary persona per person."},
            {"title": "EVP gap — Promised vs Felt", "guidance": "Per EVP item: promised vs felt, gap, evidence quote."},
            {"title": "Framework matrix", "guidance": "Persona x dimension table, unique-people counts only."},
            {"title": "Marketing matrix", "guidance": "2-axis map + segment matrix (main two for employee persona). Axes from study dimensions, never invented."},
            {"title": "Key takeaway", "guidance": "One sentence the client remembers."},
            {"title": "Recommendations — STAGE 1 Quick Wins first", "guidance": "Staged: STAGE 1 immediate, then later stages. Each action tied to evidence."},
            {"title": "Appendix", "guidance": "Per-value status / commitment / strengths & challenges, dissatisfied-issues tables, NPS summary, requested trainings."},
        ],
    },
    "report-qual-concept-test": {
        "id": "report-qual-concept-test",
        "name": "Report — Qual concept test (25 slides)",
        "name_my": "Report — Qual Concept Test",
        "kind": "report",
        "description": (
            "Qual concept-test deck (25-slide shape, Project Fighter "
            "pattern): problem / space / opportunity, persona, triggers, "
            "concept ranking, blind test, recommendations."
        ),
        "sections": [
            {"title": "Cover", "guidance": "Project title, client, date."},
            {"title": "Background & objective", "guidance": "Why this concept, what must be decided."},
            {"title": "Target market", "guidance": "Method table: who, how many, where."},
            {"title": "Summary & strategic context", "guidance": "PROBLEM / NEW SPACE / OPPORTUNITY, one line each + quotes."},
            {"title": "Market opportunity", "guidance": "Two extremes + the empty space between them."},
            {"title": "Target persona", "guidance": "Split by segment as the study needs; lifestyle, occasions, triggers."},
            {"title": "Core behavioral triggers", "guidance": "1st / 2nd / weak ranking with evidence."},
            {"title": "Consumer's desired target", "guidance": "What the consumer wants the brand to be."},
            {"title": "Brand mapping & competitor insights", "guidance": "2-axis map, competitor positions."},
            {"title": "Brand loyalties", "guidance": "Who is loyal to what, and why."},
            {"title": "Brand personification", "guidance": "Brand as a person (traits) — only when coded data supports it."},
            {"title": "Evaluation metrics", "guidance": "Concepts ranked WINNER / RUNNER-UP / LEAST; PI table by group."},
            {"title": "Per-concept results", "guidance": "One concept per slide: pros / cons + verbatim quotes."},
            {"title": "Blind product test", "guidance": "Coded samples, blind results."},
            {"title": "Recommendations", "guidance": "Positioning + formulate + touchpoints + pack / price."},
            {"title": "Thank you", "guidance": "Closing slide."},
        ],
    },
    "report-quant-full": {
        "id": "report-quant-full",
        "name": "Report — Quant full (up to 88 slides)",
        "name_my": "Report — Quant Full",
        "kind": "report",
        "description": (
            "Quantitative full report: hero T2B % + mean on every "
            "analysis slide, Total / segment splits with N and deltas, "
            "significance letters at 95%. Never show % without its base; "
            "n < 10 shows a count, never a bare %."
        ),
        "sections": [
            {"title": "Cover", "guidance": "Project title, client, date."},
            {"title": "Section divider", "guidance": "Actionable insights + 3 pillar labels + validation sample N."},
            {"title": "Timeline", "guidance": "Briefing → questionnaire → fieldwork (N) → analysis → report."},
            {"title": "Executive summary", "guidance": "KEY TAKEAWAY + 2-3 hero figures (mean X.XX/5.0 + Top-Box %) + one primary friction."},
            {"title": "Method & sample", "guidance": "Sample plan, achieved N, quota planned vs achieved, method."},
            {"title": "One question = one slide", "guidance": "Question code + full wording printed; Total + segment charts; % with (+x.x%) deltas; base N on every slide."},
            {"title": "Segment splits", "guidance": "Repeat the analysis by each split (e.g. location / profile / family size & income)."},
            {"title": "JAR / sensory battery (CLT only)", "guidance": "Just-About-Right attributes + Product DNA deep-dive per product."},
            {"title": "Blind test trio (CLT only)", "guidance": "Flavour ID + brand association + open-ended strengths."},
            {"title": "Pain points (VOC table)", "guidance": "Theme / share / quote / action table."},
            {"title": "Evaluation slides", "guidance": "Hero mean + Top-Box %, segment Prefer-by %, feature ratings table, one-line verdict per feature."},
            {"title": "Recommendations / action plan", "guidance": "Action plan + gap column (friction → fix), tied to a rating figure."},
            {"title": "Appendix — full data tables", "guidance": "Main deck = findings only; appendix holds the full tables."},
        ],
    },
    "report-topline-ua": {
        "id": "report-topline-ua",
        "name": "Report — Topline / U&A (33 slides)",
        "name_my": "Report — Topline / U&A",
        "kind": "report",
        "description": (
            "Short topline / usage-and-attitude deck: key insight "
            "summary, persona section, missions with verbatim quotes, "
            "competitive landscape, recommendations."
        ),
        "sections": [
            {"title": "Cover", "guidance": "Project title, client, date."},
            {"title": "Outlines", "guidance": "Sections in order."},
            {"title": "Setup", "guidance": "Method, sample, base."},
            {"title": "Key insight summary", "guidance": "Tables + headline conclusions, one per key insight."},
            {"title": "Persona section", "guidance": "Numbered personas, CAPS motive + CAPS label, segment matrix, 2-axis map."},
            {"title": "Missions — How & Why", "guidance": "Per mission: behaviour + verbatim quotes."},
            {"title": "Competitive landscape", "guidance": "Competitor positions, shares where the data supports them."},
            {"title": "Recommendations", "guidance": "Staged, STAGE 1 Quick Wins first."},
        ],
    },
    "report-quant-tracker": {
        "id": "report-quant-tracker",
        "name": "Report — Quant brand-health tracker",
        "name_my": "Report — Quant Tracker",
        "kind": "report",
        "description": (
            "Tracker deck (Samsung shape): KPI funnel, factor analysis, "
            "path analysis, per-segment blocks, touchpoints, campaign "
            "evaluation. Factor/path need real stats — never AI-invented."
        ),
        "sections": [
            {"title": "Headline finding", "guidance": "The one finding that matters, with base."},
            {"title": "Methodology", "guidance": "Waves, sample per wave, method."},
            {"title": "KPI funnel", "guidance": "Awareness → desire → MPSA, bases printed at every step."},
            {"title": "Factor analysis", "guidance": "Attributes grouped; needs underlying stats."},
            {"title": "Path analysis", "guidance": "Which attributes drive the KPI; needs underlying stats."},
            {"title": "Per-segment blocks", "guidance": "Same funnel per segment."},
            {"title": "Touchpoints", "guidance": "Importance by correlation."},
            {"title": "Campaign evaluation", "guidance": "TVC recall, OOH, POSM."},
            {"title": "Recommendations — CAPITALISE", "guidance": "What to capitalise on, staged."},
            {"title": "Appendix", "guidance": "Demographics, awareness, purchase stages, MPSA KPI."},
        ],
    },
    "report-tvc-effectiveness": {
        "id": "report-tvc-effectiveness",
        "name": "Report — TVC / ad effectiveness (30 slides)",
        "name_my": "Report — TVC Effectiveness",
        "kind": "report",
        "description": (
            "Ad-effectiveness deck (Pre-Dialysis shape): before-vs-after "
            "journey, significance letters (a/b/c, 95%) on every "
            "comparison table. Small-n still prints N and significance."
        ),
        "sections": [
            {"title": "Table of contents", "guidance": "Sections in order."},
            {"title": "Background & objectives", "guidance": "Campaign, what must be proven."},
            {"title": "Research design", "guidance": "N printed, method, quota."},
            {"title": "Screening / quota", "guidance": "Planned vs achieved."},
            {"title": "Key findings", "guidance": "Headline conclusions with bases."},
            {"title": "Adoption-level journey", "guidance": "Before vs After TVC."},
            {"title": "Profile", "guidance": "Who was reached."},
            {"title": "Brand awareness %", "guidance": "% with base N and significance letters."},
            {"title": "Stakeholder discussion", "guidance": "HCP / other stakeholders."},
            {"title": "Usage", "guidance": "Usage before vs after."},
            {"title": "Conclusions", "guidance": "Effective / not effective, stated plainly."},
            {"title": "Appendices", "guidance": "Full tables."},
        ],
    },
    "report-one-segment-deep-dive": {
        "id": "report-one-segment-deep-dive",
        "name": "Report — One-segment deep dive (20-24 slides)",
        "name_my": "Report — One Segment Deep Dive",
        "kind": "report",
        "description": (
            "One report per segment (JTI shape): deep profile of a "
            "single segment. Evidence = verbatim quotes attributed by "
            "source (e.g. IDI n / FGD n). Qual: counts, never %."
        ),
        "sections": [
            {"title": "Cover", "guidance": "Segment name + formal name + nickname (e.g. CLUSTER 5 — YOUNG GO GETTER (\"HAPPY-GO-LUCKY\")), age, SEC, definition, IDI roster."},
            {"title": "Personality & values", "guidance": "What they believe, with quotes."},
            {"title": "Aspirations", "guidance": "What they want next."},
            {"title": "Daily lifestyle", "guidance": "A day in their life, diary-style."},
            {"title": "Monthly budget", "guidance": "Spend in local currency + one bar chart (Quant only)."},
            {"title": "Fashion & brands", "guidance": "Brands they wear / use and why."},
            {"title": "Idols & media consumption", "guidance": "Who they follow, where they spend time."},
            {"title": "Roles & occasions", "guidance": "Role of the category, hangout & usage places."},
            {"title": "Brand choice", "guidance": "How they choose, awareness & experience."},
            {"title": "Impression toward new products", "guidance": "Openness to new, what would try."},
            {"title": "Role of other categories", "guidance": "Adjacent categories and substitutes."},
        ],
    },

    # --- 5. Employee-persona analysis starter -----------------------------
    # Follows persona-data-schema-2026-12-09-v2.md: project-configurable,
    # no fixed numbers; 5 dimensions, EVP gap, ratings; audit before AI.
    "analysis-employee-persona": {
        "id": "analysis-employee-persona",
        "name": "Analysis — Employee Persona starter",
        "name_my": "Analysis — Employee Persona",
        "kind": "analysis",
        "description": (
            "Employee-persona analysis starter: speaker mapping, coding "
            "across 5 dimensions, EVP gap, ratings, persona grouping, "
            "Python audit before any AI summary. All counts, groups, "
            "departments, rating items and persona count come from the "
            "project config."
        ),
        "sections": [
            {"title": "Project config",
             "guidance": "Set first: number of people (from roster), groups, department list, rating items + scale, persona count. No fixed numbers."},
            {"title": "Speaker mapping",
             "guidance": "Map Speaker N to department at minimum; Participant_ID only when sure, else Unmapped. Audio is split in 15-min chunks — mapping is per chunk/file, speaker numbers restart per chunk. Evidence only: intro, name-call, content/topic."},
            {"title": "Codebook — 5 dimensions",
             "guidance": "Codes grouped under the project's 5 dimensions. Human approval of the codebook before coding."},
            {"title": "Coding",
             "guidance": "Code quotes per chunk. Verbatim quotes unchanged. Uncertain spots go to the review list with file + timestamp."},
            {"title": "Ratings",
             "guidance": "One row per person per rating item. Rating items + scale from project config."},
            {"title": "EVP gap",
             "guidance": "Promised vs Felt per EVP item, with evidence quote. EVP items from project config."},
            {"title": "Persona grouping",
             "guidance": "Cluster by shared motivation, behaviour and pain points — never by job title or department alone. One primary persona per person."},
            {"title": "Python audit",
             "guidance": "Audit BEFORE any AI summary or report: mapped X / total N, personas sum to X only, quotes verbatim, counts in Python. Audit fail = no report."},
            {"title": "Report",
             "guidance": "Use the Employee Personas report starter. Names never in the report or AI — Participant_ID only."},
        ],
    },

    # --- 6. DOCX short-report starter -------------------------------------
    "docx-idi-report": {
        "id": "docx-idi-report",
        "name": "DOCX — IDI short report (2-3 pages)",
        "name_my": "DOCX — IDI Report",
        "kind": "report",
        "description": (
            "Word short report, A4, fixed 10-section order. One "
            "interview = one report. Not a transcript dump."
        ),
        "sections": [
            {"title": "Header", "guidance": "Title, client, date, respondent Participant_ID."},
            {"title": "Snapshot table", "guidance": "Key facts in one table."},
            {"title": "What the client gains", "guidance": "One short paragraph."},
            {"title": "Key findings", "guidance": "Each finding = bold short title + 1-2 short paragraphs, with evidence."},
            {"title": "Customer needs", "guidance": "Bullets."},
            {"title": "Market needs", "guidance": "Bullets."},
            {"title": "What the client should do", "guidance": "Bold imperative titles."},
            {"title": "Key quotes", "guidance": "Verbatim quotes, Participant_ID only."},
            {"title": "What is still missing", "guidance": "Limits stated explicitly."},
            {"title": "Source line", "guidance": "Where the evidence came from."},
        ],
    },

    # --- 7. Survey questionnaire starter ----------------------------------
    "survey-questionnaire-starter": {
        "id": "survey-questionnaire-starter",
        "name": "Survey questionnaire starter",
        "name_my": "Survey မေးခွန်း စတင်",
        "kind": "survey",
        "description": (
            "Quant survey questionnaire structure: screening, "
            "demographics, usage, brand funnel, attribute ratings, "
            "concept / product test, price perception, open-ended, "
            "closing. One question = one measure."
        ),
        "sections": [
            {"title": "Screening & qualification",
             "guidance": "Who qualifies: category use, brand use, quota group. Disqualify early; keep the screen short."},
            {"title": "Demographics & classification",
             "guidance": "Age, gender, location, SEC / income band, household — only what the analysis needs."},
            {"title": "Usage & behaviour",
             "guidance": "Frequency, volume, occasions, channel. One question = one measure."},
            {"title": "Brand awareness & usage funnel",
             "guidance": "Unaided then aided awareness, ever used, used most often. Funnel with base N at every step."},
            {"title": "Attribute ratings",
             "guidance": "Rating scale from project_config (e.g. 1-5). Report Top-Box / T2B % + mean. Base N printed on every question."},
            {"title": "Concept / product test block",
             "guidance": "Liking, purchase intent, pros / cons. Show the concept the same way to every respondent."},
            {"title": "Price perception",
             "guidance": "Value for money, price vs competitors. Record answers as ratings, never as amounts to charge."},
            {"title": "Open-ended",
             "guidance": "One or two open questions only. Code answers after fieldwork, never during."},
            {"title": "Closing",
             "guidance": "Thank, confirm incentive if agreed, data-use note."},
        ],
        "survey_note": "Rules: one question = one measure; base N on every question; significance needs n>=30 per cell; never show % on tiny bases — show a count instead.",
    },

    # --- 8. Recruitment form starter --------------------------------------
    "recruitment-form-starter": {
        "id": "recruitment-form-starter",
        "name": "Recruitment form starter",
        "name_my": "Recruitment Form စတင်",
        "kind": "recruitment",
        "description": (
            "Respondent recruitment form: session info, screener "
            "result, contact (internal only), assignment, attendance, "
            "incentive, consent. Respondent names stay internal — "
            "never in the report or AI."
        ),
        "sections": [
            {"title": "Project & session info",
             "guidance": "Project title, session date/time, location or link, moderator. No respondent names in the file name."},
            {"title": "Screener result reference",
             "guidance": "Screener outcome (pass / fail) and quota group. Link to the screener record, do not retype answers."},
            {"title": "Respondent contact (internal only)",
             "guidance": "Name, phone, backup contact. Internal only — never in the report or AI."},
            {"title": "Session assignment",
             "guidance": "FGD group / IDI slot, seat, arrival time. One respondent per slot."},
            {"title": "Attendance & confirmation",
             "guidance": "Confirmed / reminded / attended / no-show. Update after each contact."},
            {"title": "Incentive",
             "guidance": "Type agreed in the proposal (not the amount — amounts are filled by the owner). Mark given / not given."},
            {"title": "Consent & privacy",
             "guidance": "Consent to record, data-use note. Names internal only, never in the report or AI."},
        ],
    },

    # --- 9. Codebook starter ----------------------------------------------
    # Follows the employee-persona codebook pattern: 5 dimensions, EVP codes,
    # 3 rating tags. Dimensions, codes and rating items come from the
    # project config — this starter holds the shape, not the codes.
    "codebook-starter": {
        "id": "codebook-starter",
        "name": "Codebook starter",
        "name_my": "Codebook စတင်",
        "kind": "codebook",
        "description": (
            "Codebook structure: 5 dimensions, codes with definition + "
            "example guidance, EVP codes, 3 rating tags (1-5). Coding "
            "rules and the review list included. Dimensions, codes and "
            "rating items come from the project config."
        ),
        "sections": [
            {"title": "How to use this codebook",
             "guidance": "Read before coding. Codes come from the project config + human approval. Human approval of the codebook before coding."},
            {"title": "Dimensions (5)",
             "guidance": "Codes grouped under the project's 5 dimensions (from project config). Each dimension has a short definition; add codes only with human approval."},
            {"title": "Codes — definition + example",
             "guidance": "Each code: name, definition, when to use it, example wording guidance (never a copied verbatim quote)."},
            {"title": "EVP codes",
             "guidance": "Codes for EVP items (promised vs felt). EVP items from project config."},
            {"title": "Rating tags (1-5)",
             "guidance": "3 rating tags, scale 1-5 from project_config. One row per person per rating item."},
            {"title": "Coding rules",
             "guidance": "One primary code per quote. Verbatim quotes unchanged. Uncertain spots go to the review list — never guess a code."},
            {"title": "Review list",
             "guidance": "Unclear quotes go to the review list with file + timestamp, for the owner to listen-check only those spots."},
        ],
    },

    # --- 10. Quotation starter --------------------------------------------
    # Holds NO amounts. Amounts are filled by the owner, never by the
    # template — so this starter has no money fields at all.
    "quotation-starter": {
        "id": "quotation-starter",
        "name": "Quotation starter",
        "name_my": "Quotation စတင်",
        "kind": "proposal",
        "description": (
            "Quotation skeleton: scope, sample plan, fieldwork, "
            "analysis, deliverables, timeline, validity. Holds no "
            "amounts — the owner fills them."
        ),
        "sections": [
            {"title": "Scope & method",
             "guidance": "What the study covers, method (FGD / IDI / survey), language, locations."},
            {"title": "Sample plan",
             "guidance": "Planned N, groups, quota table. Planned vs achieved is filled after fieldwork."},
            {"title": "Fieldwork",
             "guidance": "Sessions, moderators / interviewers, training + mock interview, recording."},
            {"title": "Analysis",
             "guidance": "Steps: completeness, store, raw to clean, analyse, report. Python counting, audit before AI."},
            {"title": "Deliverables",
             "guidance": "PPTX main + DOCX topline first. Full report shape agreed with the client."},
            {"title": "Timeline",
             "guidance": "Briefing, design, fieldwork, analysis, report — dates per step."},
            {"title": "Validity note",
             "guidance": "How long this quotation stands, what changes it. Amounts are filled by the owner — this template holds no amounts."},
        ],
    },
}

# Kind labels shown in the app (Burmese first, as the Office UI uses).
KINDS = {
    "proposal": "Proposal",
    "screener": "Screener",
    "guide": "Discussion Guide",
    "report": "Report",
    "analysis": "Analysis",
    "survey": "Survey",
    "recruitment": "Recruitment",
    "codebook": "Codebook",
}

# Config keys a template may read from project_config. Nothing here has a
# fixed value — the project supplies them, or the section stays generic.
CONFIG_KEYS = (
    "n_people", "n_groups", "departments", "rating_items",
    "rating_scale", "persona_count", "colours", "fonts",
)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def list_templates(kind=None):
    """All templates, optionally filtered by kind. Returns a list of dicts."""
    items = list(TEMPLATES.values())
    if kind:
        items = [t for t in items if t["kind"] == kind]
    return items


def get_template(template_id):
    """One template dict by id, or None."""
    return TEMPLATES.get(template_id)


def resolve_template(template_id, project_config=None):
    """Return a copy of a template with project_config applied.

    Config values are only inserted where the template explicitly asks
    for them (``{n_people}`` style placeholders in guidance text).
    With no config, the template stays generic — nothing is invented.
    Unknown id raises ValueError.
    """
    tpl = TEMPLATES.get(template_id)
    if tpl is None:
        raise ValueError("Unknown template: %s" % template_id)
    import copy
    out = copy.deepcopy(tpl)
    cfg = dict(project_config or {})
    if not cfg:
        return out
    for sec in out["sections"]:
        try:
            sec["guidance"] = sec["guidance"].format(**cfg)
        except (KeyError, IndexError):
            pass  # placeholder not supplied — leave guidance generic
    return out


# ---------------------------------------------------------------------------
# Apply — fill a starter's section structure into a step's state.
#
# Evidence from app.py (office22 base, app-usage-hook-office23.py):
# - Steps store data in plain dicts, saved with the existing save_*
#   helpers; apply only transforms dicts, never writes files.
#   1.2 Proposal basis -> design.json (save_design); the proposal DOCX
#   is generated from brief + design (proposal_build); quotation ->
#   quotation_vNN.json (save_quotation). Brief -> brief.json.
#   2.1 Screener -> design.json ["questionnaire"] (save_design);
#   readiness = questionnaire has >= 1 question.
#   2.3 Discussion Guide -> design.json ["dg_text"] +
#   notes/discussion_guide.txt; editor key "dg_editor".
#   3.5 Report -> theme in .ui_prefs.json report_themes {project:
#   theme}; report type is a local selectbox, NOT persisted; there is
#   no report-structure store yet.
# - Why the screener is checklist, not question rows: the app's own
#   questionnaire checks would flag skeleton rows as fails
#   (Q-SCREENER-SECTION for every non-"Screening" section,
#   Q-OUTCOME-MISSING for no outcome rule) and any row at all would
#   falsely mark 2.1 ready (readiness = questions non-empty).
# - Why the guide IS native text: dg_text is a free-text field in the
#   app's own DG markup ("## Section N: ... (X Mins)", "> "
#   instruction lines); a skeleton parses cleanly and the editor shows
#   it directly. Timings in the skeleton sum to the session length,
#   so the app's timing check passes; uncovered objectives only warn,
#   correctly — the skeleton is unfinished by design.
# - codebook.json strips extra fields (_codebook_clean: "extra fields
#   are not kept"), so the codebook starter's checklist lives in
#   design.json, never in codebook.json.
# ---------------------------------------------------------------------------

# kind -> where its structure goes. "state" names the dict the caller
# passes in; "key" is the namespaced checklist key inside that dict
# (for native-guide mode the native field dg_text IS the structure,
# so "key" names that field instead).
STEP_TARGETS = {
    "proposal": {"step": "1.2 Proposal", "mode": "checklist",
                 "key": "template_sections_proposal",
                 "state": "design dict (notes/design.json, save_design)"},
    "screener": {"step": "2.1 Screener", "mode": "checklist",
                 "key": "template_sections_screener",
                 "state": "design dict (notes/design.json, save_design)"},
    "survey": {"step": "2.1 Screener (survey questionnaire)", "mode": "checklist",
               "key": "template_sections_survey",
               "state": "design dict (notes/design.json, save_design)"},
    "guide": {"step": "2.3 Discussion Guide", "mode": "native-guide",
              "key": "dg_text",
              "state": "design dict (notes/design.json, save_design)"},
    "recruitment": {"step": "2.2 Recruitment", "mode": "checklist",
                    "key": "template_sections_recruitment",
                    "state": "fieldwork dict (notes/fieldwork.json, save_fieldwork)"},
    "codebook": {"step": "3.3 Coding", "mode": "checklist",
                 "key": "template_sections_codebook",
                 "state": "design dict (notes/design.json, save_design) — NOT codebook.json, which strips extra fields"},
    "analysis": {"step": "3.3 Coding / 3.4 Analysis", "mode": "checklist",
                 "key": "template_sections_analysis",
                 "state": "design dict (notes/design.json, save_design)"},
    "report": {"step": "3.5 Report", "mode": "checklist",
               "key": "template_sections_report",
               "state": "caller-owned dict — no report-structure store exists yet; suggested new file notes/report_structure.json via store_write_text"},
}


def apply_target(template_id):
    """STEP_TARGETS entry for a template id, plus id/kind.

    Raises ValueError on an unknown id (same as resolve_template).
    """
    tpl = TEMPLATES.get(template_id)
    if tpl is None:
        raise ValueError("Unknown template: %s" % template_id)
    target = dict(STEP_TARGETS[tpl["kind"]])
    target["template_id"] = template_id
    target["kind"] = tpl["kind"]
    return target


def _guide_skeleton(sections):
    """DG-markup skeleton text for a guide template.

    Numbered sections follow the app's own heading format
    ("## Section N: <title> (<minutes> Mins)") so the app's timing
    check sees sequential numbers summing to the session length.
    Untimed sections (e.g. the pre-read checklist, 0 min) stay
    unnumbered. Guidance goes on "> " instruction lines. A marker
    title plus [Venue] / [Date] / [Recording — confirm] placeholders
    say this is a skeleton, not a finished guide.
    """
    lines = [
        "# DISCUSSION GUIDE — STARTER SKELETON",
        "> Starter skeleton — fill in each section with real questions, then save. This is structure only, not a finished guide.",
        "Venue: [Venue] | Date: [Date] | Recording: [Recording — confirm]",
        "",
    ]
    n = 0
    for sec in sections:
        title = str(sec.get("title") or "").strip()
        guidance = str(sec.get("guidance") or "").strip()
        minutes = sec.get("minutes")
        if not title:
            continue
        if isinstance(minutes, int) and minutes > 0:
            n += 1
            lines.append("## Section %d: %s (%d Mins)" % (n, title, minutes))
        else:
            lines.append("## %s" % title)
        if guidance:
            lines.append("> %s" % guidance)
        lines.append("")
    return "\n".join(lines).strip() + "\n"


def apply_template(template_id, step_state, project_config=None, replace=False):
    """Apply a starter template's section structure into a step's state.

    ``step_state`` is the step's stored-data dict (design dict,
    fieldwork dict, or a caller-owned dict for reports — see
    STEP_TARGETS / apply_target). Returns ``(new_state, report)``.
    Never mutates ``step_state``. Pure: no Streamlit, no files, no AI.

    Rules (all mandatory):
    - Structure/guidance only, never filled client content. Checklist
      slots start with ``content`` "" for the researcher to write.
    - Never silently overwrite user data: only empty slots are filled.
      A non-empty Discussion Guide is never replaced; a checklist that
      already holds researcher-written content is never replaced.
    - Unknown template id raises ValueError (same as resolve_template);
      a non-dict step_state raises TypeError.
    - ``report`` is {"template_id", "template_name", "kind", "step",
      "mode", "state_key", "filled": [titles],
      "skipped": [{"title", "reason"}], "changed": bool} — the caller
      shows filled vs skipped, and must NOT claim success when
      "changed" is False.
    - ``replace=True`` only replaces an existing checklist of a
      DIFFERENT template when every slot's content is still empty.
    """
    if not isinstance(step_state, dict):
        raise TypeError("step_state must be a dict, got %s" % type(step_state).__name__)
    import copy
    resolved = resolve_template(template_id, project_config)  # ValueError on unknown id
    target = STEP_TARGETS[resolved["kind"]]
    out = copy.deepcopy(step_state)
    sections = [s for s in resolved["sections"] if str(s.get("title") or "").strip()]
    report = {
        "template_id": template_id,
        "template_name": resolved["name"],
        "kind": resolved["kind"],
        "step": target["step"],
        "mode": target["mode"],
        "state_key": target["key"],
        "filled": [],
        "skipped": [],
        "changed": False,
    }
    if target["mode"] == "native-guide":
        if str(out.get("dg_text") or "").strip():
            for sec in sections:
                report["skipped"].append({
                    "title": sec["title"],
                    "reason": "Discussion Guide already has text — edit it; apply never overwrites",
                })
            return out, report
        out["dg_text"] = _guide_skeleton(sections)
        report["filled"] = [s["title"] for s in sections]
        report["changed"] = True
        return out, report
    # Checklist mode: one namespaced key per step, one template at a time.
    key = target["key"]
    existing = out.get(key)
    if isinstance(existing, dict) and existing.get("template_id") == template_id:
        for sec in sections:
            report["skipped"].append({
                "title": sec["title"],
                "reason": "Already applied (%s)" % template_id,
            })
        return out, report
    if isinstance(existing, dict) and existing.get("template_id"):
        if not replace:
            for sec in sections:
                report["skipped"].append({
                    "title": sec["title"],
                    "reason": "Already applied: %s — clear it first" % existing.get("template_id"),
                })
            return out, report
        old_sections = existing.get("sections") or []
        has_content = any(
            isinstance(s, dict) and str(s.get("content") or "").strip()
            for s in old_sections
        )
        if has_content:
            for sec in sections:
                report["skipped"].append({
                    "title": sec["title"],
                    "reason": "Existing template has researcher content — refusing to replace",
                })
            return out, report
    elif key in out and existing is not None:
        # Something unrecognised already lives under the key — never
        # overwrite what we cannot identify.
        for sec in sections:
            report["skipped"].append({
                "title": sec["title"],
                "reason": "Something unrecognised is already stored under %s — clear it first" % key,
            })
        return out, report
    entries = []
    for sec in sections:
        entry = {"title": sec["title"], "guidance": sec["guidance"], "content": ""}
        if isinstance(sec.get("minutes"), int):
            entry["minutes"] = sec["minutes"]
        entries.append(entry)
    out[key] = {"template_id": template_id, "template_name": resolved["name"], "sections": entries}
    report["filled"] = [s["title"] for s in sections]
    report["changed"] = True
    return out, report


def clear_applied_template(step_state, kind, force=False):
    """Remove a step's applied-template checklist.

    Returns ``(new_state, removed, reason)``. Never mutates the input.
    Refuses when the checklist holds researcher-written content unless
    ``force=True``. A missing checklist removes nothing (removed False).
    Unknown kind raises ValueError. Guide templates apply as dg_text,
    not a checklist — clear those by emptying the guide text instead.
    """
    if not isinstance(step_state, dict):
        raise TypeError("step_state must be a dict, got %s" % type(step_state).__name__)
    target = STEP_TARGETS.get(kind)
    if target is None:
        raise ValueError("Unknown template kind: %s" % kind)
    if target["mode"] != "checklist":
        return step_state, False, "Guide templates apply as dg_text, not a checklist — clear by emptying the guide text"
    import copy
    out = copy.deepcopy(step_state)
    key = target["key"]
    existing = out.get(key)
    if not isinstance(existing, dict) or not existing.get("template_id"):
        return out, False, "Nothing applied under %s" % key
    has_content = any(
        isinstance(s, dict) and str(s.get("content") or "").strip()
        for s in (existing.get("sections") or [])
    )
    if has_content and not force:
        return out, False, "Checklist holds researcher content — refusing to clear without force=True"
    del out[key]
    return out, True, "Cleared %s" % existing.get("template_id")


# ---------------------------------------------------------------------------
# Streamlit render — one function, called from the app menu tab.
# Import streamlit lazily so the module (and its tests) work without it.
# ---------------------------------------------------------------------------

def render_templates_page(st, project_config=None):
    """Render the Templates page.

    Shows templates grouped by kind; selecting one shows its section
    structure; "Use this starter" stores the choice in
    ``st.session_state["template_chosen"]`` and returns
    ``(template_id, sections)``. The caller then applies it with
    ``apply_template(template_id, step_state)`` and saves the returned
    dict — this module never writes files or calls AI. Returns
    (None, None) until a template is chosen.
    """
    st.subheader("Templates")
    st.caption("Starters — structure only. Fill with your own project data.")
    kind = st.selectbox(
        "Kind",
        ["all"] + sorted(KINDS),
        format_func=lambda k: "All kinds" if k == "all" else KINDS.get(k, k),
        key="templates_kind",
    )
    items = list_templates(None if kind == "all" else kind)
    labels = ["%s — %s" % (t["name"], t["name_my"]) for t in items]
    choice = st.selectbox("Template", labels, key="templates_pick")
    tpl = items[labels.index(choice)] if labels else None
    if tpl is None:
        return None, None
    st.markdown("**%s**" % tpl["name"])
    st.write(tpl["description"])
    resolved = resolve_template(tpl["id"], project_config)
    for i, sec in enumerate(resolved["sections"], 1):
        mins = sec.get("minutes")
        head = "%d. %s" % (i, sec["title"])
        if mins:
            head += " (%d min)" % mins
        st.markdown("**%s**" % head)
        st.write(sec["guidance"])
    if st.button("Use this starter", key="templates_use"):
        st.session_state["template_chosen"] = tpl["id"]
        return tpl["id"], resolved["sections"]
    chosen = st.session_state.get("template_chosen")
    if chosen:
        chosen_tpl = resolve_template(chosen, project_config)
        return chosen, chosen_tpl["sections"]
    return None, None


# ---------------------------------------------------------------------------
# App hook — what app.py / rf_office.py need. Menu wiring itself belongs
# to rf_office.py (SM.Consultant); this is only the import + call.
# ---------------------------------------------------------------------------

APP_PY_NEED = {
    "import": "from rf_templates import render_templates_page",
    "call": (
        "render_templates_page(st, project_config=project_config)  "
        "# inside the Templates menu tab (item 20); "
        "project_config is the project's own dict "
        "(n_people, n_groups, departments, rating_items, rating_scale, "
        "persona_count, colours, fonts) or None"
    ),
    "menu": "Templates tab lives in rf_office.py menu (item 20); this module only renders it.",
    "returns": "(template_id, sections) when the user presses 'Use this starter'; the caller then applies it (see 'apply' below) and saves.",
    "files_written": "None — this module never writes files or calls AI.",
    "apply": {
        "import": "from rf_templates import apply_template, apply_target, clear_applied_template",
        "what": (
            "apply_template(template_id, step_state, project_config=None, replace=False) "
            "-> (new_state, report). Pure: no Streamlit, no files, no AI. "
            "Never mutates step_state. Unknown id raises ValueError."
        ),
        "routing": (
            "Which dict to pass, per template kind (see apply_target(template_id)): "
            "proposal / screener / survey / guide / codebook / analysis -> the design dict, "
            "i.e. load_design(), saved back with save_design() (notes/design.json). "
            "recruitment -> the fieldwork dict, i.e. load_fieldwork(), saved with "
            "save_fieldwork() (notes/fieldwork.json). "
            "report -> a caller-owned dict; NO report-structure store exists yet, so the "
            "caller persists it as a NEW file notes/report_structure.json via "
            "store_write_text('notes', 'report_structure.json', json.dumps(new_state)). "
            "Guide is the only native mode: apply writes design['dg_text'] (the skeleton); "
            "every other kind stores a checklist under a namespaced key "
            "(template_sections_<step>) inside the passed dict."
        ),
        "caller_steps": (
            "1) After render_templates_page returns (template_id, sections), load the "
            "step dict for that kind (see 'routing'). "
            "2) new_state, report = apply_template(template_id, step_dict, project_config). "
            "3) If report['changed'] is False, show report['skipped'] reasons and save "
            "NOTHING — never claim success. "
            "4) If changed, save new_state with the step's save_* helper (save_design / "
            "save_fieldwork / store_write_text for reports), then show report['filled'] "
            "vs report['skipped']. "
            "5) Guide only: also set st.session_state['dg_editor'] = new_state['dg_text'] "
            "so the editor shows the skeleton at once (the editor seeds from dg_text "
            "only when the key is absent — the same direct set the AI-draft flow uses). "
            "6) Checklist kinds only: render the applied sections on the step page from "
            "new_state[target key] — one content field per section, saved back into the "
            "same key with the same save_* helper when the researcher writes. "
            "7) Never call apply twice on the same dict without re-loading it first."
        ),
        "session_keys_touched": (
            "Guide only: 'dg_editor' (set to the new dg_text). Suggested report key: "
            "'template_apply_report' (the apply report dict, for the filled-vs-skipped "
            "message). Nothing else — apply itself touches no session state."
        ),
        "never": (
            "Never save inside apply (it is pure). Never write a checklist into "
            "codebook.json — the app's _codebook_clean drops extra fields, so the "
            "codebook starter lives in design.json. Never put template guidance into "
            "a content field (brief/design text) — guidance stays in the checklist "
            "or, for guides, on '> ' instruction lines."
        ),
    },
}
