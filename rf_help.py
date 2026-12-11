"""rf_help.py — item 27, Help (SM.Consultant, office21).

A short guide: what each of the 10 sub-steps (1.1–3.5) is for and what counts as "done", plus the menu
tabs File / Review / Export / View. Plain text only: no data is read, nothing is written, no AI.

One render function:  render_help(st, L=None, kind="guide", version="", focus=None)
    L      optional  L(en, mm) -> text in the display language (defaults to English)
    kind   "guide" (the per-step guide) or "about"
    focus  optional sub-step id ("3.2") — that step is listed first and marked
help_html(L, kind, version, focus) returns the same content as one HTML string (pure — used by tests).

The "done" rules repeat what the app's own substep_status() counts; if that function changes, change
STEPS here too. The Myanmar wording is a DRAFT (not yet checked by the owner).
"""
from __future__ import annotations

MM_IS_DRAFT = True
APP_PY_NEED = "None. rf_office.py calls render_help(st, L, kind, version, focus) for the Help dialog and File > Help."

# (id, EN name, MM name, EN what to do, MM what to do, EN done when, MM done when)
STEPS = [
    ("1.1", "Client Brief", "Client Brief",
     "Write down what the client asked for: background, objectives, target group, timing, budget. Paste the brief and let AI fill the form, or type it.",
     "Client က တောင်းဆိုထားတာကို ရေးမှတ်ပါ: နောက်ခံ၊ ရည်ရွယ်ချက်၊ ပစ်မှတ်အုပ်စု၊ အချိန်၊ ဘတ်ဂျက်။ Brief ကို paste လုပ်ပြီး AI နဲ့ ဖြည့်နိုင်သလို ကိုယ်တိုင်လည်း ရိုက်နိုင်ပါတယ်။",
     "the brief is saved with at least one field filled.", "ကွက်လပ် အနည်းဆုံးတစ်ခု ဖြည့်ပြီး brief ကို သိမ်းပြီးရင်။"),
    ("1.2", "Proposal", "Proposal",
     "Turn the brief into the proposal: research design, sample, timeline, quotation. Client approval is shown only — it never blocks the next step.",
     "Brief ကနေ proposal ရေးပါ: သုတေသနဒီဇိုင်း၊ sample၊ အချိန်ဇယား၊ quotation။ Client approval ကို ပြရုံပဲ — နောက်အဆင့်ကို မတားပါ။",
     "the proposal file is saved.", "Proposal ဖိုင် သိမ်းပြီးရင်။"),
    ("2.1", "Screener", "Screener",
     "Write the questions that decide who can join the study.",
     "ဘယ်သူတွေ ပါဝင်နိုင်မလဲ ဆုံးဖြတ်တဲ့ မေးခွန်းတွေ ရေးပါ။",
     "the screener has at least one question saved.", "Screener မှာ မေးခွန်း အနည်းဆုံးတစ်ခု သိမ်းပြီးရင်။"),
    ("2.2", "Recruitment", "လူရွေးချယ်ခြင်း",
     "Keep the list of participants and the session plan (who, which group, when).",
     "ပါဝင်သူစာရင်းနဲ့ session အစီအစဉ် (ဘယ်သူ၊ ဘယ်အုပ်စု၊ ဘယ်အချိန်) ကို ထားပါ။",
     "there is at least one participant, or a session plan.", "ပါဝင်သူ အနည်းဆုံးတစ်ယောက် သို့ session အစီအစဉ် ရှိရင်။"),
    ("2.3", "Discussion Guide / Survey", "Discussion Guide / Survey",
     "Write the discussion guide for groups and interviews, or the questionnaire for a survey project.",
     "အုပ်စုဆွေးနွေးပွဲ၊ အင်တာဗျူးအတွက် discussion guide သို့ survey project အတွက် မေးခွန်းလွှာ ရေးပါ။",
     "the guide is saved (for a survey project: the questionnaire).", "Guide သိမ်းပြီးရင် (survey project ဆိုရင် မေးခွန်းလွှာ)။"),
    ("3.1", "Transcripts", "Transcript",
     "Bring in what people said: upload audio to transcribe, or paste / upload a transcript.",
     "လူတွေပြောခဲ့တာကို ထည့်ပါ: အသံဖိုင်တင်ပြီး transcribe လုပ်ပါ၊ သို့ transcript ကို paste / upload လုပ်ပါ။",
     "there is at least one transcript.", "Transcript အနည်းဆုံးတစ်ခု ရှိရင်။"),
    ("3.2", "Data Cleansing", "ဒေတာသန့်စင်ခြင်း",
     "Run the data checks on the transcripts and fix what they flag before analysing.",
     "Analysis မလုပ်ခင် transcript တွေကို data check စစ်ပြီး ပြထားတာတွေကို ပြင်ပါ။",
     "the checks were run on at least one file.", "ဖိုင် အနည်းဆုံးတစ်ခုကို စစ်ပြီးရင်။"),
    ("3.3", "Coding", "Coding",
     "Keep the codebook and the coded quotes; map speakers to personas. Skipping it never blocks the later steps, but it does not count as done.",
     "Codebook နဲ့ code တပ်ထားတဲ့ quote တွေကို ထားပါ; ပြောသူတွေကို persona နဲ့ ချိတ်ပါ။ ကျော်သွားလည်း နောက်အဆင့်ကို မတားပါ၊ ဒါပေမယ့် ပြီးတယ်လို့ မရေတွက်ပါ။",
     "the codebook is saved with at least one code.", "Code အနည်းဆုံးတစ်ခုနဲ့ codebook သိမ်းပြီးရင်။"),
    ("3.4", "Analysis", "Analysis",
     "Run the analysis. Every finding should show its base (n=), a quote and its source — check them before you use a finding.",
     "Analysis လုပ်ပါ။ တွေ့ရှိချက်တိုင်းမှာ အခြေခံအရေအတွက် (n=)၊ quote နဲ့ ရင်းမြစ် ပါရမယ် — မသုံးခင် စစ်ပါ။",
     "at least one analysis is saved.", "Analysis အနည်းဆုံးတစ်ခု သိမ်းပြီးရင်။"),
    ("3.5", "Report", "Report",
     "Build the report from the saved analysis and export it (PowerPoint, Word).",
     "သိမ်းထားတဲ့ analysis ကနေ report လုပ်ပြီး ထုတ်ယူပါ (PowerPoint၊ Word)။",
     "at least one report file is saved.", "Report ဖိုင် အနည်းဆုံးတစ်ခု သိမ်းပြီးရင်။"),
]

# (EN name, MM name, EN text, MM text)
MENUS = [
    ("File", "File", "The File screen: open or start a project, Info (progress, rename, recent files), Timeline (deadlines), Trash (deleted files), Account. 'Home' or the back arrow returns to the Dashboard.",
     "File မျက်နှာပြင်: project ဖွင့်ရန်/အသစ်စရန်၊ Info (တိုးတက်မှု၊ နာမည်ပြောင်း၊ မကြာသေးခင်ကဖိုင်)၊ Timeline (သတ်မှတ်ရက်)၊ Trash (ဖျက်ထားတဲ့ဖိုင်)၊ Account။ 'Home' သို့ နောက်ပြန်မြှား နှိပ်ရင် Dashboard ကို ပြန်ရောက်ပါတယ်။"),
    ("Review", "Review", "Shortcuts to the checks: data checks, coded quotes, the review list and the Python audit.",
     "စစ်ဆေးချက်တွေဆီ တိုက်ရိုက်သွားရန်: data check၊ code တပ်ထားတဲ့ quote၊ review စာရင်းနဲ့ Python audit။"),
    ("Export", "Export", "The export buttons and the project's files. With the Analysis | Report menu it sits under the Report tab.",
     "ထုတ်ယူတဲ့ခလုတ်တွေနဲ့ project ရဲ့ ဖိုင်များ။ Analysis | Report menu မှာ Report tab အောက်မှာ ရှိပါတယ်။"),
    ("View", "View", "Language, light or dark theme, font size, and Customize (rename, hide or reorder the steps).",
     "ဘာသာစကား၊ အလင်း/အမှောင် အပြင်အဆင်၊ စာလုံးအရွယ်နဲ့ Customize (အဆင့်တွေကို နာမည်ပြောင်း၊ ဖျောက်၊ အစီအစဉ်ပြောင်း)။"),
]

CSS = ("<style>.rfh h4{margin:.6rem 0 .3rem;font-size:1rem}.rfh table{width:100%;border-collapse:collapse;font-size:.9rem}"
       ".rfh td{padding:.32rem .45rem;border-top:1px solid rgba(128,128,128,.28);vertical-align:top;line-height:1.75}"
       ".rfh td.k{white-space:nowrap;font-weight:600}.rfh tr.on td{background:rgba(31,122,77,.12)}"
       ".rfh .d{display:block;opacity:.8;font-size:.86rem}.rfh .v,.rfh .n{opacity:.7;font-size:.82rem;margin-top:.5rem}</style>")


def _esc(s) -> str:
    return str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def help_html(L=None, kind: str = "guide", version: str = "", focus=None) -> str:
    L = L or (lambda en, mm: en)
    v = '<div class="v">ResearchFlow Master' + ((" · " + _esc(version)) if version else "") + "</div>"
    if kind == "about":
        return (CSS + '<div class="rfh"><p>' + _esc(L(
            "ResearchFlow Master — one place for a market-research project, from the client brief to the report.",
            "ResearchFlow Master — Client brief ကနေ report အထိ သုတေသန project တစ်ခုလုံးကို တစ်နေရာတည်းမှာ လုပ်ဖို့။"))
            + "</p><p>" + _esc(L("Your files stay in your own project folder. Numbers are counted by the app from saved files.",
                                 "ဖိုင်တွေက ကိုယ့် project folder ထဲမှာပဲ ရှိတယ်။ ကိန်းဂဏန်းတွေကို သိမ်းထားတဲ့ဖိုင်ကနေ app က ရေတွက်တယ်။"))
            + "</p>" + v + "</div>")
    focus = str(focus) if focus else None
    steps = sorted(STEPS, key=lambda s: s[0] != focus) if focus else list(STEPS)
    rows = ""
    for sid, en, mm, den, dmm, wen, wmm in steps:
        rows += ('<tr class="' + ("on" if sid == focus else "") + '"><td class="k">' + _esc(sid + " " + L(en, mm)) + "</td><td>" + _esc(L(den, dmm))
                 + '<span class="d">' + _esc(L("Done when ", "ပြီးတယ်လို့ ရေတွက်တာ — ") + L(wen, wmm)) + "</span></td></tr>")
    menus = "".join('<tr><td class="k">' + _esc(L(a, b)) + "</td><td>" + _esc(L(c, d)) + "</td></tr>" for a, b, c, d in MENUS)
    note = L("", "မြန်မာစာသားက မူကြမ်းပါ (မစစ်ရသေး)။")
    return (CSS + '<div class="rfh"><h4>' + _esc(L("The 10 steps", "အဆင့် ၁၀ ဆင့်")) + '</h4><table>' + rows + "</table><h4>"
            + _esc(L("The menu", "Menu")) + "</h4><table>" + menus + "</table><p>"
            + _esc(L("The ribbon under the menu shows the tools of the open tab. The sheet tabs at the bottom switch the sections of the open step. "
                     "The Summary pane at the right shows what is saved and the next step.",
                     "Menu အောက်က ribbon မှာ ဖွင့်ထားတဲ့ tab ရဲ့ ခလုတ်တွေ ပေါ်တယ်။ အောက်ခြေ sheet tab တွေက ဖွင့်ထားတဲ့အဆင့်ရဲ့ အပိုင်းတွေကို ပြောင်းပေးတယ်။ "
                     "ညာဘက် Summary မှာ သိမ်းပြီးသားနဲ့ နောက်အဆင့်ကို ပြတယ်။")) + "</p>"
            + (('<div class="n">' + _esc(note) + "</div>") if note else "") + v + "</div>")


def render_help(st, L=None, kind: str = "guide", version: str = "", focus=None) -> None:
    st.markdown(help_html(L, kind, version, focus), unsafe_allow_html=True)
