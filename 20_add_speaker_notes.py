"""Step 20: write "Things to say.docx" (plain-English explanation for each slide, limitations and likely questions).

The explanation lives in this Word document and NOT in the PowerPoint notes (Omolara's choice, 2026-12-10), so this
step also clears any speaker notes from the presentation. The slides themselves are left exactly as they are
(they were edited and approved after step 19), so never rebuild the presentation with step 19.

Every number comes from the dissertation (Chapter 4) or the result files.

Run from the Project folder:  python3 code/20_add_speaker_notes.py
"""
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from pptx import Presentation

ROOT = Path(__file__).resolve().parent.parent
PPTX = ROOT / "Presentation - HITL Ticket Classification.pptx"
GUIDE = ROOT / "Things to say.docx"

# (minutes, say, if_asked) for each slide. Spoken English, so "I" is fine here.
NOTES = [
    (0.5,
     ["Good evening, everyone. My name is Omolara Ibikunle. My project is about AI that sorts IT support tickets, and "
      "whether it helps to have a person check the AI's work.",
      "I will take about twenty minutes, and then I am happy to answer your questions."],
     []),

    (2,
     ["Start with the everyday picture. When you contact an IT service desk, a ticket is created. A lot of companies now "
      "use AI to read each ticket and put it in a category, such as Hardware or Access. The category decides which team "
      "gets it.",
      "If the AI picks the wrong category, the ticket goes to the wrong team and the person waits longer.",
      "The usual safety net is to add a person who checks the AI. This is called human in the loop. Most people think "
      "this must always help.",
      "But a big review of 106 experiments, by Vaccaro and colleagues in 2024, found that a person and an AI together "
      "often did worse than the better one working alone. So the real question is not whether to add a person, but "
      "where and when a person actually helps.",
      "Also, none of the studies I found had tested this on IT support tickets. That is the gap my project fills."],
     ["What does human in the loop mean? A person is part of the process, for example checking or correcting the AI's "
      "answer before it is used."]),

    (1.5,
     ["I had two research questions. Question 1 is about accuracy: does a person checking the AI improve accuracy, "
      "compared with the AI alone? Question 2 is about trust: how does having a person involved change how much people "
      "trust the system?",
      "A hypothesis is a prediction that I can test. I made four.",
      "One: if a person only checks the tickets the AI is unsure about, accuracy goes up. Two: checking every ticket "
      "will not always be better. Three: a stricter rule for security tickets will catch most of the risky mistakes "
      "for a small extra effort. Four: people will trust the system more with a person involved, but their trust may "
      "not match how well it really performs.",
      "I will come back to each of these with the answer."],
     []),

    (2.5,
     ["The study has two parts, shown in this diagram.",
      "Part A, at the top, is a computer simulation. I used a public set of 47,837 real IT support tickets. I kept 80 "
      "percent to teach the AI and set aside 20 percent, which is 9,568 tickets, only for the final test. So the AI was "
      "always tested on tickets it had never seen.",
      "The AI is called DistilBERT. It is a smaller, faster version of a well-known language model, and it reads each "
      "word in the context of the words around it. On its own, it put 88.5 percent of the test tickets in the right "
      "category.",
      "The person checking was simulated by the computer. I gave the simulated person mistakes: sometimes changing a "
      "correct answer, sometimes missing a wrong one, from 0 to 20 percent. I repeated each setting 100 times.",
      "Part B, at the bottom, is an anonymous survey. 46 people answered it, mostly IT professionals. It was approved "
      "by the university ethics committee.",
      "One important point: accuracy here means putting the ticket in the right category. That is the first step "
      "towards solving it, but it is not the full fix. The dataset does not say whether tickets were solved."],
     ["Why a simulation? Real reviewers would need recruiting, training and time, and every person is different, so the "
      "results would be hard to repeat. The simulation lets me test many levels of reviewer mistakes fairly, on exactly "
      "the same tickets.",
      "Why DistilBERT? It was the most accurate in my tests, 88.1 percent against 86.0 percent for the best simple "
      "method. It is small enough to train in about an hour on a free GPU."]),

    (2,
     ["I compared four ways of working, all on exactly the same 9,568 tickets. That is important, because it means any "
      "difference comes only from how much human checking there is.",
      "One: AI only, nobody checks.",
      "Two: selective review. A person only checks the tickets where the AI is less than 70 percent sure.",
      "Three: the same, plus a stricter rule for Administrative rights tickets, because a wrong decision there could "
      "give someone access they should not have. Those tickets are checked unless the AI is at least 95 percent sure.",
      "Four: full review. A person checks every ticket.",
      "The flow chart shows how one ticket is routed. The dashed box is the extra security rule, used only in the "
      "third way of working."],
     ["Why Administrative rights? It is the only category in the dataset that is clearly about giving people privileges, "
      "so a mistake there is a security risk, not just a delay. The same idea would apply to other security categories, "
      "each with its own settings."]),

    (3.5,
     ["This is the slide about why I chose these numbers. I will keep it simple.",
      "First, the AI's confidence has to be honest. If the AI says it is 80 percent sure, it should be right about 80 "
      "percent of the time. Models like this are known to be too confident. So I used a standard fix called "
      "temperature scaling. It does not change the AI's answer, it only corrects how sure it claims to be. The gap "
      "between confidence and accuracy fell from 6.0 percent to 2.3 percent. The graph shows the result on the test "
      "tickets. The closer the dots are to the dashed line, the more honest the confidence.",
      "Second, why 70 percent. I fixed it using only the training tickets, never the test tickets, so I could not pick "
      "the number that made the results look best. At 70 percent, the tickets the AI kept were right about 93 percent "
      "of the time, but the tickets it sent for checking were right only about half of the time. So the person spends "
      "their time where the mistakes are, and only about 1 ticket in 10 needs checking. 70 percent is a balance. A "
      "higher number catches more mistakes but needs more checking. A company can move it up or down.",
      "Third, why 95 percent for Administrative rights. Before testing, I set two safety targets: no more than 1 "
      "percent of these tickets wrong without a human check, and at least 98 percent of the ones accepted "
      "automatically must be correct. I tested 70, 80, 90, 95 and 99 percent. 95 percent, with a watch value of 1 "
      "percent, was the lightest rule that met both targets."],
     ["What is a watch value? If the AI puts a ticket in another category but still gives Administrative rights at least "
      "a 1 percent chance, the ticket is checked anyway. It catches risky tickets the AI has put in the wrong place.",
      "Why not 90 percent for everything? I tested it as a check. It gave the highest accuracy, but it needed 2,386 "
      "reviews, more than twice the 1,028 needed at 70 percent. So 70 percent was the better balance.",
      "Is 70 percent the best possible number? No, and I do not claim that. It is a sensible balance, and my check "
      "from 50 to 90 percent shows the trade-off clearly.",
      "The targets for the security rule are my own judgement of a reasonable level of risk, not a published "
      "standard. A company would set its own."]),

    (3,
     ["This graph is the main result. The flat blue line is the AI alone, at 88.5 percent. Along the bottom, the "
      "simulated person gets more careless from left to right. 0/0 is a perfect person. 20/20 means they wrongly "
      "change 20 percent of right answers and miss 20 percent of wrong ones.",
      "The orange line is checking only the uncertain tickets. It stays above the blue line everywhere, between 91.7 "
      "and 93.9 percent, even with a careless person. So the answer to Research Question 1 is yes, as long as the "
      "checking is aimed at the uncertain tickets. Hypothesis 1 is supported.",
      "The yellow line is checking every ticket. With a perfect person it reaches 100 percent. But with a careless "
      "person it falls to about 80 percent, which is worse than no checking at all. The reason is simple. The AI was "
      "already right on 88 tickets out of 100, so a person checking everything spends most of the time looking at "
      "answers that were fine, and every careless change turns a right answer into a wrong one.",
      "Checking everything only beats the AI alone if the person wrongly changes fewer than about 1 in 10 right "
      "answers. So Hypothesis 2 is supported, under the assumptions I stated."],
     ["What is 88 tickets out of 100 based on? 8,465 of the 9,568 test tickets were already right. So each extra 1 "
      "percent of wrongly changed answers turns about 85 right tickets into wrong ones.",
      "Are the differences real or luck? I used a test called McNemar's test, which compares two methods on the same "
      "tickets. Selective review beat the AI alone in every one of the 100 runs at every setting."]),

    (2,
     ["Now the security rule. Without it, 35 wrong Administrative rights tickets were never seen by a person. With it, "
      "only 5 were missed. That is 86 percent fewer.",
      "But it has a cost. It added 869 extra reviews, which is 85 percent more than selective review alone, and most "
      "of those tickets were already correct. In the right-hand graph, the star is the security rule. It leaves far "
      "fewer risky tickets unchecked than any single threshold that sends a similar number of tickets for checking.",
      "With a very careless person, the extra checking did more harm than good.",
      "So Hypothesis 3 is partly supported. The safety part is supported, but the effort was not small. In practice, "
      "it is worth it where a wrong decision is costly and the people checking have time to be careful."],
     ["Does this work for other security categories? In principle yes, with thresholds set for each category. My dataset "
      "only had one, so I could only test one."]),

    (2.5,
     ["Now the second research question, about trust. 46 people answered the survey, mostly IT professionals.",
      "82.6 percent said having a person check the AI makes them trust it more. Only 6.5 percent would be comfortable "
      "with the AI working alone. And 91.3 percent wanted a person to check security requests.",
      "On the right: when asked to pick one approach, most people, 65.2 percent, chose selective review with stricter "
      "security checks. That is the approach my simulation supports. Nobody chose AI alone.",
      "On the left is the interesting part. When people rated each approach on its own, they felt most comfortable "
      "with full review, 4.2 out of 5. But my simulation shows that full review is only the most accurate when the "
      "person almost never makes mistakes. So how comfortable people feel does not fully match how well something "
      "works.",
      "So the answer to Research Question 2 is yes, a person involved raises trust. Hypothesis 4 is partly supported."],
     ["Is 46 people enough? It met my target of 30 to 50, and it is enough for counts, averages and themes. But it is "
      "small and self-selected. That is one of my limitations.",
      "Why did full review score highest? Checking everything feels safest. People tend to prefer more checking even "
      "when it does not improve accuracy. This matches what other studies found about trust."]),

    (2,
     ["To sum up. Research Question 1: yes, a human check improves accuracy when it is aimed at the tickets the AI is "
      "unsure about. Checking everything is not automatically safer. Research Question 2: a human check raises trust, "
      "but how comfortable people feel does not fully match how well it works.",
      "In a real service desk, this means: send the uncertain tickets and the security tickets to people. Measure how "
      "often your reviewers wrongly change right answers before deciding to check everything. Keep checking that the "
      "AI's confidence stays honest over time. And for high-risk tickets, reviewers can check the suggested fix, not "
      "only the category.",
      "My limits are these. The person checking was simulated. I measured sorting into categories, not the full fix. "
      "And the dataset has only one security category. For future work, I would test with real service desk staff "
      "and measure whether tickets are actually resolved.",
      "Thank you. I am happy to take questions."],
     ["See the limitations list in the speaking guide, and answer using: what the limit is, why it matters, and what I "
      "did about it or what comes next."]),
]

LIMITS = [
    ("The person checking was simulated, not real.",
     "Real reviewers may behave differently from the simulated one.",
     "I tested a wide range of mistake levels, from 0 to 20 percent, and repeated each 100 times. Next step: test with real service desk staff."),
    ("Real reviewers' mistakes may not be random.",
     "In my simulation, mistakes were random. Real people may make more mistakes on hard tickets, as another study found.",
     "I say this openly. It is a main reason for the next step of testing with real staff."),
    ("I measured putting a ticket in the right category, not solving it.",
     "The dataset does not say whether tickets were solved, so I could not measure the full fix.",
     "Right category is the first step, because it sends the ticket to the right team. Measuring real resolution is a separate future project."),
    ("The mistake rates are assumptions.",
     "There is no published data on how often real service desk reviewers wrongly change right answers.",
     "That is why I tested a range, and why I recommend organisations measure their own reviewers' mistakes first."),
    ("One dataset, one model, one security category.",
     "Results may not be exactly the same on another service desk, another model, or another security category.",
     "The pattern comes from how many tickets were right and wrong, so it is likely to hold more widely, but the exact numbers will not. The same rule can be used for other security categories, with their own thresholds."),
    ("The survey was small and self-selected.",
     "46 people, found through LinkedIn and sharing, mostly IT professionals. It may not represent all users, and people with strong views about AI may be more likely to reply.",
     "It met my target of 30 to 50 people and is enough for counts and themes. It shows what people say they would trust, not how they act with a real system."),
    ("The security targets are my own judgement.",
     "The 1 percent and 98 percent targets are not from a published standard.",
     "Every organisation would set its own level of risk. My method shows how to do it."),
    ("The AI was a little over-confident in the middle range.",
     "In the 80 to 90 percent band, the AI said about 86 percent but was right about 75 percent of the time.",
     "Calibration helped overall, but organisations should check the thresholds on their own tickets."),
    ("Effort was counted in tickets, not time.",
     "I counted how many tickets a person would check, not how long each takes.",
     "It is a fair estimate of workload, but not a measure of real time."),
]

QA = [
    ("What is the main thing you found?",
     "A human check helps most when it is aimed at the tickets the AI is unsure about. Checking everything is not automatically safer, even though people feel it is."),
    ("Is 88.5 percent good?",
     "It is a solid starting point for a model that was trained in about an hour on a free GPU. The point of the study is not the AI's score, but what happens when people check it."),
    ("What would you do differently or next?",
     "Test with real service desk staff, and measure whether tickets are really resolved, not only categorised."),
    ("What is calibration, in simple words?",
     "Making the AI's \"I am 80 percent sure\" mean it really is right about 80 percent of the time."),
    ("Why did you not use real reviewers?",
     "It would need recruitment, training and time, and every person is different, so it would be hard to repeat. The simulation lets me test many levels of reviewer mistakes on the same tickets. Real reviewers are the next step."),
    ("How can a company use this?",
     "Send uncertain and security-sensitive tickets to people, measure how often reviewers wrongly change right answers before checking everything, keep checking the AI's confidence over time, and for high-risk tickets let reviewers check the suggested fix too."),
    ("Why is your title about classification when the idea was resolution?",
     "Because the data only tells us the category of each ticket, not whether it was fixed. Putting a ticket in the right category is the first step towards solving it. Measuring real resolution is future work."),
    ("What does \"hypothesis partly supported\" mean?",
     "Part of the prediction held up and part did not. For Hypothesis 3, the security rule did cut risky mistakes from 35 to 5, but the extra effort was not small. For Hypothesis 4, people did trust it more with a person involved, but they felt safest with full review, which is not always the most accurate."),
]


def clear_notes():
    prs = Presentation(PPTX)
    assert len(prs.slides) == len(NOTES) == 10
    for slide in prs.slides:
        if slide.has_notes_slide:
            slide.notes_slide.notes_text_frame.text = ""
    prs.save(PPTX)
    print(f"cleared the speaker notes from {len(prs.slides)} slides in {PPTX.name}")


def write_guide():
    d = Document()
    st = d.styles["Normal"]
    st.font.name = "Arial"
    st.font.size = Pt(11)

    d.add_heading("Things to say", 0)
    d.add_paragraph("Evaluating the Effectiveness of Human in the Loop Feedback on the Accuracy of AI Driven IT Ticket "
                    "Classification. Omolara Ibikunle.")
    d.add_heading("The main message", 1)
    p = d.add_paragraph()
    p.add_run("A human check helps most when it is aimed at the tickets the AI is unsure about. Checking everything is "
              "not automatically safer, even though people feel it is.").bold = True

    d.add_heading("Timing (30 minutes)", 1)
    d.add_paragraph("Talk for about 22 minutes and keep about 8 minutes for questions. If the 30 minutes is for the talk "
                    "only, slow down on slides 6, 7 and 9, which are the most important.")
    t = d.add_table(rows=1, cols=3)
    t.style = "Light Grid Accent 1"
    for c, h in zip(t.rows[0].cells, ("Slide", "Topic", "Minutes")):
        c.text = h
    topics = ["Title", "The problem", "Research questions and hypotheses", "How the study was done",
              "Four ways of working", "Why 70% and 95%", "Answer to Research Question 1", "The security rule",
              "Answer to Research Question 2", "Conclusion and use in practice"]
    for i, (topic, n) in enumerate(zip(topics, NOTES), 1):
        r = t.add_row().cells
        r[0].text, r[1].text, r[2].text = str(i), topic, "%g" % n[0]
    r = t.add_row().cells
    r[1].text, r[2].text = "Total", "%g" % sum(n[0] for n in NOTES)

    d.add_heading("Tips", 1)
    for s in ["Speak slowly and use the words on the slide. Point at the graph while you talk.",
              "If you forget something, say the main message again. It is always correct.",
              "If you do not know an answer, say: \"I did not test that, but I would expect... and it would be a good "
              "next step.\" That is an honest and strong answer.",
              "Use the same three steps for every limitation: what the limit is, why it matters, and what you did "
              "about it or what comes next.",
              "Keep this document open or printed next to you. The slides have no notes."]:
        d.add_paragraph(s, style="List Bullet")

    d.add_heading("Slide by slide: what to say", 1)
    for i, (topic, n) in enumerate(zip(topics, NOTES), 1):
        d.add_heading(f"Slide {i}", 2)
        sub = d.add_paragraph()
        sub.add_run(f"{topic} (about {n[0]:g} minute{'' if n[0] == 1 else 's'})").italic = True
        for para in n[1]:
            d.add_paragraph(para)
        if n[2]:
            q = d.add_paragraph()
            q.add_run("If asked:").bold = True
            for a in n[2]:
                d.add_paragraph(a, style="List Bullet")

    d.add_heading("The limitations: be ready for this question", 1)
    d.add_paragraph("Say them yourself, calmly. Panels respect an honest list of limits. For each one: what it is, why it "
                    "matters, what you did about it or what comes next.")
    for i, (what, why, did) in enumerate(LIMITS, 1):
        d.add_paragraph(what, style="List Number").runs[0].bold = True
        d.add_paragraph("Why it matters: " + why)
        d.add_paragraph("What I did or what is next: " + did)
    d.add_paragraph()
    p = d.add_paragraph()
    p.add_run("If you only have time for three: ").bold = True
    p.add_run("(1) the person checking was simulated, so the next step is real staff; (2) I measured the right category, "
              "not the full fix; (3) the survey was small and self-selected.")

    d.add_heading("Other questions you may get", 1)
    for q, a in QA:
        d.add_paragraph(q, style="List Number").runs[0].bold = True
        d.add_paragraph(a)

    d.add_heading("Key numbers to remember", 1)
    for s in ["47,837 tickets; 9,568 used for the final test (20 percent).",
              "AI alone: 88.5 percent correct.",
              "Selective review (70 percent): about 1 ticket in 10 checked; accuracy 91.7 to 93.9 percent.",
              "Full review: 100 percent with a perfect person; about 80 percent with a careless one.",
              "Security rule (95 percent): wrong security tickets left unchecked fell from 35 to 5; 85 percent more reviews.",
              "Survey: 46 people; 82.6 percent trust it more with a human; 6.5 percent happy with AI alone; 65.2 percent "
              "chose selective review with security checks; full review rated the most comfortable (4.20 out of 5)."]:
        d.add_paragraph(s, style="List Bullet")
    d.save(GUIDE)
    print(f"saved {GUIDE.name}")


if __name__ == "__main__":
    clear_notes()
    write_guide()
