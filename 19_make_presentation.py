"""Step 19: build the 10-slide presentation for the panel, with speaker notes.

Draws one new chart (results/figure_survey_summary.png) from results/survey_results.json and reuses the
dissertation figures. Every number on the slides comes from the dissertation (Chapter 4) or the result files.
Writes "Presentation - HITL Ticket Classification.pptx" in the Project folder.

Run from the Project folder:  python3 code/19_make_presentation.py
"""
import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parent.parent
RES = ROOT / "code" / "results"
OUT = ROOT / "Presentation - HITL Ticket Classification.pptx"
SURVEY = json.loads((ROOT / "results" / "survey_results.json").read_text())

TITLE = "Evaluating the Effectiveness of Human in the Loop Feedback on the Accuracy of AI Driven IT Ticket Classification"
NAVY, GOLD, INK, INK2 = "123C54", "E8A33D", "0B0B0B", "52514E"
CONDS = ["AI only", "Selective review", "Selective review\n+ security rule", "Full review"]
COLS = ["#2a78d6", "#eb6834", "#1baf7a", "#eda100"]      # the same colour for each condition as in the dissertation


# ---------- the survey chart ----------

def survey_chart():
    plt.rcParams.update({"font.family": "Arial", "font.size": 12, "text.color": "#0b0b0b",
                         "axes.labelcolor": "#0b0b0b", "xtick.color": "#52514e", "ytick.color": "#52514e",
                         "axes.edgecolor": "#b9b8b2", "axes.linewidth": 0.8})
    stmt = {s["no"]: s for s in SURVEY["statements"]}
    means = [stmt[n]["mean"] for n in (4, 6, 7, 5)]           # AI only, selective, selective + rule, full
    pref = SURVEY["preference"]
    chosen = [pref["AI only, no human review"], pref["Human reviews only uncertain cases"],
              pref["Human reviews only uncertain cases, with stricter checks for security-sensitive requests"],
              pref["Human reviews every case"]]
    y = list(range(len(CONDS)))[::-1]
    fig, (a, b) = plt.subplots(1, 2, figsize=(11, 4.2), gridspec_kw={"wspace": 0.08})
    # (a) a dot plot, because a 1 to 5 rating has no zero to start a bar from
    for yi, m, c in zip(y, means, COLS):
        a.plot([1, m], [yi, yi], color="#e4e3df", linewidth=2, zorder=1)
        a.scatter(m, yi, s=150, color=c, edgecolor="white", linewidth=2, zorder=3)
        a.text(m + 0.12, yi, f"{m:.2f}", va="center", fontsize=12, color="#0b0b0b")
    a.set_xlim(1, 5.4)
    a.set_xticks([1, 2, 3, 4, 5])
    a.set_xticklabels(["1\nStrongly\ndisagree", "2", "3\nNeutral", "4", "5\nStrongly\nagree"])
    a.set_yticks(y)
    a.set_yticklabels(CONDS)
    a.set_title("(a) “I would be comfortable relying on…”\nmean rating, 46 respondents", loc="left", fontsize=13)
    # (b) bars from zero
    for yi, (k, pc), c in zip(y, chosen, COLS):
        b.barh(yi, pc, height=0.55, color=c, edgecolor="white", linewidth=2)
        b.text(pc + 1.5, yi, f"{pc:.1f}% ({k})", va="center", fontsize=12, color="#0b0b0b")
    b.set_xlim(0, 85)
    b.set_yticks(y)
    b.set_yticklabels([])
    b.set_xlabel("Share of respondents (%)")
    b.set_title("(b) Chosen as the one approach they\nwould feel most comfortable relying on", loc="left", fontsize=13)
    for ax in (a, b):
        ax.set_ylim(-0.6, len(CONDS) - 0.4)          # the same rows in both panels
        ax.spines[["top", "right"]].set_visible(False)
        ax.grid(axis="x", color="#e4e3df", linewidth=0.8)
        ax.set_axisbelow(True)
        ax.tick_params(length=0)
    out = RES / "figure_survey_summary.png"
    fig.savefig(out, dpi=220, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


# ---------- slide helpers ----------

def rgb(h):
    return RGBColor.from_string(h)


def text_box(slide, x, y, w, h, paras, size=20, color=INK, bold_first=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    """paras: list of strings or (text, level) tuples. Level 1 is indented. Text between ** is bold."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    for i, item in enumerate(paras):
        text, level = (item, 0) if isinstance(item, str) else item
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(8)
        bullet = level >= 0 and not text.startswith("§")
        text = text.lstrip("§")
        if bullet and level == 0:
            text = "•\t" + text
        elif bullet and level == 1:
            text = "–\t" + text
        p.level = max(level, 0)
        if bullet:
            ppr = p._p.get_or_add_pPr()
            ppr.set("marL", str(int(Inches(0.32 + 0.3 * level))))
            ppr.set("indent", str(-int(Inches(0.32))))
        for j, part in enumerate(text.split("**")):
            if not part:
                continue
            r = p.add_run()
            r.text = part
            r.font.size = Pt(size - 2 * max(level, 0))
            r.font.color.rgb = rgb(color)
            r.font.bold = (j % 2 == 1) or (bold_first and i == 0)
    return tb


def new_slide(prs, title, notes):
    s = prs.slides.add_slide(prs.slide_layouts[6])        # blank
    bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, Inches(1.05))
    bar.fill.solid(); bar.fill.fore_color.rgb = rgb(NAVY); bar.line.fill.background()
    acc = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, Inches(1.05), prs.slide_width, Inches(0.07))
    acc.fill.solid(); acc.fill.fore_color.rgb = rgb(GOLD); acc.line.fill.background()
    text_box(s, 0.45, 0.12, 12.4, 0.85, ["§" + title], size=30, color="FFFFFF", anchor=MSO_ANCHOR.MIDDLE)
    n = len(prs.slides)
    text_box(s, 12.3, 7.05, 0.9, 0.35, ["§" + str(n)], size=12, color=INK2, align=PP_ALIGN.RIGHT)
    s.notes_slide.notes_text_frame.text = notes
    return s


def picture(slide, path, x, y, max_w, max_h):
    w, h = Image.open(path).size
    k = min(max_w / w, max_h / h)
    pw, ph = w * k, h * k
    slide.shapes.add_picture(str(path), Inches(x + (max_w - pw) / 2), Inches(y + (max_h - ph) / 2), Inches(pw), Inches(ph))


def callout(slide, x, y, w, h, big, small):
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    box.fill.solid(); box.fill.fore_color.rgb = rgb("EAF3F6"); box.line.color.rgb = rgb(NAVY)
    box.adjustments[0] = 0.08
    if isinstance(small, list):          # a heading and a list of points
        text_box(slide, x + 0.25, y + 0.2, w - 0.5, h - 0.4, ["§" + big] + small, size=17, color=NAVY,
                 bold_first=True, anchor=MSO_ANCHOR.MIDDLE)
    else:
        text_box(slide, x + 0.15, y + 0.1, w - 0.3, h - 0.2, ["§" + big, "§" + small], size=16, color=NAVY,
                 bold_first=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


# ---------- the slides ----------

def build():
    survey_png = survey_chart()
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)

    # 1. Title
    s = prs.slides.add_slide(prs.slide_layouts[6])
    bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    bg.fill.solid(); bg.fill.fore_color.rgb = rgb(NAVY); bg.line.fill.background()
    acc = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.9), Inches(4.15), Inches(2.2), Inches(0.08))
    acc.fill.solid(); acc.fill.fore_color.rgb = rgb(GOLD); acc.line.fill.background()
    text_box(s, 0.9, 1.3, 11.5, 2.7, ["§" + TITLE], size=36, color="FFFFFF", bold_first=True, anchor=MSO_ANCHOR.BOTTOM)
    text_box(s, 0.9, 4.45, 11.5, 2.2, ["§Omolara Ibikunle", "§Master of Science in DevOps, TU Dublin (Tallaght Campus)",
                                        "§Supervisor: Mr Kevin Bayliss"], size=20, color="FFFFFF")
    s.notes_slide.notes_text_frame.text = (
        "Good morning. My research asks a simple question: when AI sorts IT support tickets, does it help to have a "
        "person check its work, and does that make people trust it more? I tested this with a simulation on almost "
        "48,000 real IT tickets and a survey of 46 people.")

    # 2. The problem
    s = new_slide(prs, "The problem", (
        "Service desks get thousands of tickets. AI can read each one and decide which category it belongs to, and so "
        "which team should get it. If the category is wrong, the ticket goes to the wrong team and the user waits. "
        "The usual safety net is to have a person check the AI. Most people assume this always helps. But a large "
        "review of 106 experiments by Vaccaro and colleagues in 2024 found that, on average, a person and an AI working "
        "together did worse than the better of the two working alone. So the real question is not whether to add a "
        "human, but where and when a human check actually helps.\n\n"
        "If asked what 'human in the loop' means: it means a person is part of the AI process, for example checking "
        "or correcting the AI's answer before it is used."))
    text_box(s, 0.6, 1.5, 7.6, 5.5, [
        "Service desks use AI to **sort tickets into categories** (Hardware, Access, Administrative rights…)",
        "A wrong category sends the ticket to the **wrong team**",
        "Common safety net: **a person checks the AI** (“human in the loop”)",
        "But in 106 experiments, a person + AI often did **worse** than the best of the two alone (Vaccaro, Almaatouq and Malone, 2024)",
        "No study found had tested this on **IT support tickets**"], size=21)
    callout(s, 8.7, 1.8, 4.0, 2.2, "Does a human check help?", "Not always. It depends on which tickets are checked and how careful the checker is.")
    callout(s, 8.7, 4.4, 4.0, 2.2, "Trust matters too", "People must also trust the system, and trust may not match accuracy.")

    # 3. Research questions and hypotheses
    s = new_slide(prs, "Research questions and hypotheses", (
        "I had two research questions. The first is about accuracy: does a targeted human check make the AI more "
        "accurate than the AI alone? 'Targeted' means a person only checks the tickets the AI is unsure about. The "
        "second is about trust: how does having a human involved affect how much people trust these systems?\n\n"
        "From these I made four hypotheses, which are predictions I could test. One: checking only the uncertain "
        "tickets will beat AI alone. Two: checking every ticket will not always be better. Three: a stricter rule for "
        "security tickets will catch most of the risky mistakes for a small extra effort. Four: people will trust the "
        "system more with a human involved, but their trust may not match how well it really performs."))
    text_box(s, 0.6, 1.45, 12.2, 2.2, [
        "**Research Question 1:** Does targeted human in the loop feedback improve accuracy compared with AI only?",
        "**Research Question 2:** How does human involvement affect user trust in AI based IT support systems?"], size=21)
    text_box(s, 0.6, 3.55, 12.2, 3.6, [
        "§**Hypotheses (predictions tested)**",
        "**1.** Checking only the tickets the AI is unsure about gives higher accuracy than AI alone",
        "**2.** Checking every ticket will not always give better results",
        "**3.** A stricter rule for security-sensitive tickets catches most risky mistakes for a modest extra effort",
        "**4.** People trust AI more when a human is involved, but this may not match how well it performs"], size=19)

    # 4. How the study was done
    s = new_slide(prs, "How the study was done", (
        "The study had two parts. Part A is a simulation. I used a public dataset of 47,837 real IT support tickets "
        "from Kaggle. I kept 80 percent for training and set aside 20 percent, 9,568 tickets, for the final test, so "
        "the model was always tested on tickets it had never seen. The AI model is DistilBERT, a smaller and faster "
        "version of Google's BERT language model, which reads each word in the context of the words around it. On its "
        "own it put 88.5 percent of tickets in the right category.\n\n"
        "The reviewer was simulated, not a real person. I gave the simulated reviewer two kinds of mistake: wrongly "
        "changing a correct answer, and missing a wrong one, from 0 to 20 percent each, and ran each setting 100 times.\n\n"
        "Part B is an anonymous survey on Microsoft Forms, approved by the TU Dublin ethics committee, answered by 46 "
        "people, mostly IT professionals.\n\n"
        "Important: accuracy here means putting the ticket in the right category, which is the first step in solving "
        "it, not the full fix. The dataset does not say whether tickets were solved.\n\n"
        "If asked why a simulation: real reviewers would need recruitment, training and time, and every person differs, "
        "so the results would be hard to repeat. The simulation lets me test many reviewer error levels fairly on "
        "exactly the same tickets."))
    picture(s, RES / "research_design_diagram.png", 0.4, 1.3, 12.5, 4.25)
    text_box(s, 0.6, 5.65, 12.2, 1.5, [
        "47,837 public IT tickets · AI model: **DistilBERT** · tested on 9,568 unseen tickets · reviewer simulated with mistakes from 0 to 20%",
        "“Accuracy” = **ticket put in the correct category** (the first step to solving it), not the full fix"], size=17)

    # 5. The four conditions
    s = new_slide(prs, "Four ways of working, compared on the same tickets", (
        "I compared four ways of working, all on exactly the same 9,568 tickets, so any difference comes only from "
        "how much human checking there is. One: AI only, no checking. Two: selective review, where a person checks "
        "only tickets where the AI is less than 70 percent sure. Three: the same, plus a stricter rule for "
        "Administrative rights tickets, because a wrong decision there could give someone access they should not have. "
        "Four: full review, where a person checks every ticket.\n\n"
        "This flow chart shows how a ticket is routed. The dashed box is the extra security rule, used only in the "
        "third way of working.\n\n"
        "If asked why Administrative rights: it is the only category in the dataset that is clearly about granting "
        "privileges. The same logic would apply to other security-sensitive categories, with their own thresholds."))
    picture(s, RES / "figure_routing_rules.png", 0.5, 1.3, 7.9, 5.9)
    text_box(s, 8.6, 1.5, 4.4, 5.6, [
        "**1. AI only:** no checking",
        "**2. Selective review:** a person checks tickets where the AI is **less than 70%** sure",
        "**3. Selective + security rule:** also checks Administrative rights tickets below **95%**",
        "**4. Full review:** a person checks **every** ticket"], size=19)

    # 6. Why 70 and 95 percent
    s = new_slide(prs, "Why 70% and 95% confidence? The scientific reason", (
        "This is the key decision, so I want to explain it carefully.\n\n"
        "Step one: the confidence has to be honest. When the AI says it is 80 percent sure, it should be right about "
        "80 percent of the time. Language models like this one are known to be overconfident (Chen and colleagues, "
        "2023). So I used a standard fix called temperature scaling. It does not change the AI's answer, it only "
        "corrects how sure it claims to be. The calibration error fell from 6.0 to 2.3 percent. The graph shows the "
        "result on the test tickets: the dots are close to the dashed line, where confidence equals accuracy.\n\n"
        "Step two: 70 percent for all tickets. I chose it on the training data only, never on the test data, so I "
        "could not pick the number that made the results look best. At 70 percent, the tickets the AI kept were right "
        "93 percent of the time, while the tickets it sent for checking were right only about half the time. So the "
        "person spends their time where the mistakes are, and only about 1 ticket in 10 needs checking.\n\n"
        "Step three: 95 percent for Administrative rights. Before testing, I set two safety targets: no more than 1 "
        "percent of these tickets left wrong without a human check, and at least 98 percent of the ones accepted "
        "automatically must be correct. I tested 70, 80, 90, 95 and 99 percent with different watch values. 95 percent "
        "with a 1 percent watch value was the lightest rule that met both targets.\n\n"
        "If asked why not 90 percent for everything: I tested it as a check. It gave the highest accuracy, but it "
        "sent 2,386 tickets for review, more than twice as many as 70 percent. So 70 percent was the better balance "
        "between accuracy and human effort.\n\n"
        "If asked what a watch value is: if the AI puts a ticket somewhere else but still gives Administrative rights "
        "at least a 1 percent chance, the ticket is checked anyway. This catches risky tickets the AI has misplaced."))
    picture(s, RES / "figure_calibration.png", 0.35, 1.35, 6.2, 5.0)
    text_box(s, 0.5, 6.45, 6.0, 0.8, ["§Dots near the dashed line = the AI's confidence can be trusted"], size=14, color=INK2,
             align=PP_ALIGN.CENTER)
    text_box(s, 6.8, 1.4, 6.3, 5.9, [
        "**First, make confidence honest:** temperature scaling made “x% sure” mean right about x% of the time (error 6.0% → 2.3%)",
        "**70% for all tickets:** chosen on training data only. Kept tickets were 93% correct; sent tickets only 50%. About **1 in 10** tickets checked",
        "**95% for Administrative rights:** two safety targets set in advance (≤1% left wrong unchecked, ≥98% of accepted correct). 95% was the lightest rule that met both",
        "**Why not 90% for all?** Highest accuracy, but **2,386 reviews**, more than twice as many"], size=17)

    # 7. Results: accuracy (RQ1)
    s = new_slide(prs, "Answer to Research Question 1: yes, when the check is aimed", (
        "This graph is the main result. The flat blue line is the AI alone, 88.5 percent. Along the bottom, the "
        "simulated reviewer gets more careless from left to right.\n\n"
        "Selective review, the orange line, beat the AI alone at every level, between 91.7 and 93.9 percent, even "
        "with a careless reviewer. So the answer to Research Question 1 is yes, as long as the checking is aimed at "
        "the uncertain tickets. Hypothesis 1 is supported.\n\n"
        "Full review, the yellow line, reached 100 percent with a perfect reviewer, but dropped to about 80 percent "
        "with a careless one, worse than no checking at all. The reason is simple: the AI was already right on 88 "
        "percent of tickets, so in full review the person mostly checks answers that were already correct, and every "
        "careless change makes a right answer wrong. Full review only beats the AI alone if the reviewer wrongly "
        "changes fewer than about 1 in 10 correct answers. Hypothesis 2 is supported, under the stated assumptions.\n\n"
        "All the main differences were tested with McNemar's test, which compares two methods on the same tickets."))
    picture(s, RES / "figure_accuracy_by_error.png", 0.35, 1.3, 7.6, 5.95)
    text_box(s, 8.2, 1.45, 4.85, 5.8, [
        "AI alone: **88.5%** correct",
        "Checking the uncertain 10.7%: **91.7% to 93.9%**, better than AI alone at **every** error level",
        "Checking every ticket: **100%** with a perfect reviewer, but **80%** with a careless one",
        "Why? The AI is usually right, so a person checking everything mostly changes answers that were already correct",
        "§**Hypothesis 1 supported · Hypothesis 2 supported** (under the stated assumptions)"], size=18)

    # 8. Security rule
    s = new_slide(prs, "The security rule: safer, but at a cost", (
        "The security rule did its job. Without it, 35 wrong Administrative rights tickets were never seen by a "
        "person. With it, only 5 were missed. That is 86 percent fewer.\n\n"
        "But it was not cheap. It added 869 extra reviews, 85 percent more than selective review alone, and most of "
        "those tickets were already correct. In the right-hand graph, the star shows the security rule: far fewer "
        "risky tickets left unchecked than any single threshold that sends the same share of tickets. With a careless "
        "reviewer, though, the extra checks did more harm than good.\n\n"
        "So Hypothesis 3 is partly supported: the safety part is supported, but the effort was not 'modest'. In "
        "practice, it is worth it where wrong access is costly and reviewers have time to check carefully."))
    picture(s, RES / "figure_threshold_tradeoff.png", 0.35, 1.35, 8.3, 4.6)
    text_box(s, 0.5, 6.0, 8.0, 1.2, ["§Star = selective review + security rule; numbers on the lines are the general confidence threshold"],
             size=14, color=INK2, align=PP_ALIGN.CENTER)
    text_box(s, 8.9, 1.5, 4.2, 5.7, [
        "Wrong Administrative rights tickets left unchecked: **35 → 5**",
        "Cost: **85% more reviews** (10.7% → 19.8% of tickets)",
        "Worth it when wrong access is costly and reviewers are careful",
        "§**Hypothesis 3 partly supported**"], size=19)

    # 9. Survey (RQ2)
    s = new_slide(prs, "Answer to Research Question 2: people trust AI more with a human", (
        "46 people answered the survey, mostly IT professionals. 82.6 percent said having a human check the AI makes "
        "them trust it more, and only 6.5 percent would be comfortable with the AI working alone. 91.3 percent wanted "
        "a human to check security-sensitive requests.\n\n"
        "On the right: when asked to choose one approach, most people, 65.2 percent, chose selective review with "
        "stricter security checks. That is exactly the approach my simulation supports. Nobody chose AI only.\n\n"
        "On the left is the interesting part. When people rated each approach on its own, they felt most comfortable "
        "with full review, 4.20 out of 5. But the simulation shows full review is only the most accurate when the "
        "reviewer almost never makes mistakes. So people's comfort does not fully follow how well each approach "
        "performs. Hypothesis 4 is partly supported.\n\n"
        "If asked whether 46 is enough: it met my target of 30 to 50, and it is enough for counts and averages. It is "
        "a small, self-selected sample, which I list as a limitation."))
    picture(s, survey_png, 0.35, 1.35, 12.6, 4.45)
    text_box(s, 0.6, 5.85, 12.2, 1.45, [
        "**82.6%** say a human check makes them trust AI more · only **6.5%** comfortable with AI alone · **91.3%** want a human on security requests",
        "Most chose the approach the simulation supports, but **full review felt the most comfortable** · **Hypothesis 4 partly supported**"], size=17)

    # 10. Conclusion
    s = new_slide(prs, "Conclusion and what it means in practice", (
        "To sum up. Research Question 1: yes, a human check improves accuracy when it is aimed at the tickets the AI "
        "is unsure about. Checking everything is not automatically safer. Research Question 2: a human check raises "
        "trust, but people's comfort does not fully match performance.\n\n"
        "For a real service desk: send the uncertain tickets and the security-sensitive tickets to people; measure how "
        "often reviewers wrongly change correct answers before deciding to check everything; keep checking that the "
        "AI's confidence stays honest over time; and for high-risk tickets, reviewers can check the suggested fix, not "
        "only the category.\n\n"
        "The main limits: the reviewer was simulated, I measured categorisation not the full fix, and only one "
        "security category exists in the dataset. Future work: test with real service desk staff, and measure "
        "resolution itself.\n\n"
        "Thank you. I am happy to take questions."))
    text_box(s, 0.6, 1.4, 6.1, 5.8, [
        "§**Answers**",
        "**Research Question 1:** yes, when the check is aimed at tickets the AI is unsure about. Checking everything is **not** automatically safer",
        "**Research Question 2:** a human check raises trust, but comfort does not fully match performance",
        "§**Limits:** simulated reviewer · category, not the full fix · one security category",
        "§**Future work:** real service desk staff · measure resolution"], size=18)
    callout(s, 7.1, 1.4, 5.8, 4.2, "In practice (production)", [
        "Send uncertain and security-sensitive tickets to people",
        "Measure how often reviewers make mistakes before checking everything",
        "Keep checking that the AI's confidence stays honest over time",
        "For high-risk tickets, reviewers can check the **suggested fix**, not only the category",
        "Use the same rule for other security-sensitive categories"])
    text_box(s, 7.1, 5.75, 5.8, 1.2, ["§Thank you. Questions?"], size=28, color=NAVY, bold_first=True, align=PP_ALIGN.CENTER,
             anchor=MSO_ANCHOR.MIDDLE)

    prs.save(OUT)
    print(f"saved {OUT.name} ({len(prs.slides)} slides) and {survey_png.name}")


if __name__ == "__main__":
    build()
