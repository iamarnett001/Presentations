"""Generate Pure The Journey review slides for Days 35–37."""

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

OUTPUT_PATH = "/workspace/Pure_The_Journey_Days_35-37_Review.pptx"

NAVY = RGBColor(0x1A, 0x2E, 0x4A)
SLATE = RGBColor(0x3D, 0x4F, 0x5F)
ACCENT = RGBColor(0x8B, 0x6B, 0x3D)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_BG = RGBColor(0xF4, 0xF1, 0xEB)

SLIDES = [
    {
        "day": "Day 35",
        "title": "Choose Vulnerability",
        "questions": [
            "Why is it so difficult to be vulnerable?",
            "How does vulnerability connect me with grace?",
        ],
        "key_points": [
            "Lift the gates of your heart (Psalm 24:3–7): clean hands and a pure heart open the way for God to enter and fight your battles.",
            "Vulnerability means “able to be wounded” (Latin vulnus). Heart “cataracts” / heavy gates block vision and keep God out.",
            "When you expose tender wounds, God protects you. Self-fortressing limits God’s reach, buries wounds, and shrinks your impact.",
            "The Enemy uses fear, isolation, and shame; God designed vulnerability for His glory and greater grace (Eric Demeter).",
            "Tools: surrender pain to others, get a battle buddy, name feelings aloud, ask for help with purity, explore wounds beneath struggles.",
            "Open wide your hearts (2 Corinthians 6:11): vulnerability brings depth, security in God, wisdom, and authentic pursuit of purity.",
        ],
        "morning": [
            "Meditate on the temptation to build heavy defensive gates around your heart—especially when impurity makes you feel unsafe.",
            "Journal: Draw your “cataracta” (heart barricades). Note when and why you use them (fear of rejection, feeling misunderstood, shame).",
        ],
        "evening": [
            "Read the devotional aloud.",
            "Journal: Write “vulnerable” and list words, phrases, or scriptures for the benefits of vulnerability (God’s protection, grace, following Jesus).",
            "Reflect: How does being vulnerable make you more like Jesus?",
        ],
    },
    {
        "day": "Day 36",
        "title": "Positive Boundaries",
        "questions": [
            "How is filling up your spiritual tank related to purity?",
            "How do positive boundaries bring a full life?",
        ],
        "key_points": [
            "Jesus came to give life in all its fullness (John 10:10); Satan preys on empty spaces.",
            "Positive boundaries = intentional actions you WILL take to fill your soul (vs. negative boundaries = what you won’t do).",
            "Keep your tank full: green pastures, rumination on God’s word, and daily first/last 20 minutes with God.",
            "Don’t run on empty (Luke 11:24–26): a swept-clean but empty house attracts evil; a full soul is best protected.",
            "From Dave: loneliness was the #1 feeling before acting out—fill relationally with friends who know and accept you.",
            "Examples: spiritual conversations, nature, art/journaling, serving others, learning, exercise, healthy cooking.",
            "Fill up before the gauge hits half empty so you have reserve for times of testing (Psalm 37:4; Psalm 23).",
        ],
        "morning": [
            "Meditate: “Like a house brimming with life and light, the soul is best protected when it is full.”",
            "Journal: Positive boundaries are intentional activities that celebrate beauty, deepen relationships, grow talents, or rest your soul.",
        ],
        "evening": [
            "Choose one positive boundary to add to your schedule for the coming week.",
            "Reread the devotional alone.",
            "Journal: What are my green pastures? What wholesome activities make me feel whole? What is my vision of the full life?",
        ],
    },
    {
        "day": "Day 37",
        "title": "Purity as a Lifestyle",
        "questions": [
            "How does a pure life transform into a legacy?",
            "What type of lifestyle will lead to sustained victory?",
        ],
        "key_points": [
            "Purity is a path, not a destination—a lifelong process, not a one-time event (Psalm 119:9–10).",
            "Extended freedom costs continual acknowledgment of weakness; pride that “it’s gone forever” invites relapse.",
            "Legacy = learning from the past, living in the present, building for the future—an interconnected network where stronger help weaker.",
            "Four pillars: Learning (God’s word & recovery insights), Loving (true intimacy replaces false intimacy), Limits (spacious freedom), Lavish (abundant life in God’s creation).",
            "Invest in relationships where you are fully known and others feel safe to be fully known.",
            "Don’t take the plunge: addictive neuropathways go dormant but don’t disappear—a “little thrill” can reactivate old circuits.",
        ],
        "morning": [
            "Meditate: Your purity legacy will help redeem others and yourself through learning, loving, limiting, and a full, lavish lifestyle.",
            "Journal: Write a legacy statement—how will your long-term example help others find and maintain a pure heart?",
        ],
        "evening": [
            "Read the lesson aloud.",
            "Journal: Under the headings Learning, Loving, Limits, and Lavish Lifestyle, write ways to practice each for a lifetime.",
        ],
    },
]


def set_run_font(run, *, size=Pt(14), bold=False, color=SLATE, name="Calibri"):
    run.font.name = name
    run.font.size = size
    run.font.bold = bold
    run.font.color.rgb = color


def add_title_bar(slide, day, title):
    bar = slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(10), Inches(1.05))
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()

    box = slide.shapes.add_textbox(Inches(0.45), Inches(0.12), Inches(9.1), Inches(0.85))
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = f"{day}: {title}"
    set_run_font(run, size=Pt(28), bold=True, color=WHITE)


def add_section_heading(slide, text, top):
    box = slide.shapes.add_textbox(Inches(0.45), top, Inches(9.1), Inches(0.35))
    tf = box.text_frame
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = text
    set_run_font(run, size=Pt(16), bold=True, color=ACCENT)


def add_bullets(slide, items, top, height, font_size=Pt(12), color=SLATE):
    box = slide.shapes.add_textbox(Inches(0.55), top, Inches(8.95), height)
    tf = box.text_frame
    tf.word_wrap = True
    tf.clear()

    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.level = 0
        p.space_after = Pt(4)
        run = p.add_run()
        run.text = item
        set_run_font(run, size=font_size, color=color)


def add_reflection_panel(slide, morning, evening, top):
    panel = slide.shapes.add_shape(1, Inches(0.45), top, Inches(9.1), Inches(2.05))
    panel.fill.solid()
    panel.fill.fore_color.rgb = LIGHT_BG
    panel.line.color.rgb = ACCENT

    morning_box = slide.shapes.add_textbox(Inches(0.6), top + Inches(0.12), Inches(4.25), Inches(1.85))
    morning_tf = morning_box.text_frame
    morning_tf.word_wrap = True
    p = morning_tf.paragraphs[0]
    run = p.add_run()
    run.text = "Morning Reflection"
    set_run_font(run, size=Pt(13), bold=True, color=NAVY)
    for item in morning:
        p = morning_tf.add_paragraph()
        p.level = 0
        p.space_before = Pt(2)
        run = p.add_run()
        run.text = f"• {item}"
        set_run_font(run, size=Pt(11), color=SLATE)

    evening_box = slide.shapes.add_textbox(Inches(5.0), top + Inches(0.12), Inches(4.4), Inches(1.85))
    evening_tf = evening_box.text_frame
    evening_tf.word_wrap = True
    p = evening_tf.paragraphs[0]
    run = p.add_run()
    run.text = "Evening Reflection"
    set_run_font(run, size=Pt(13), bold=True, color=NAVY)
    for item in evening:
        p = evening_tf.add_paragraph()
        p.level = 0
        p.space_before = Pt(2)
        run = p.add_run()
        run.text = f"• {item}"
        set_run_font(run, size=Pt(11), color=SLATE)


def build_slide(prs, data):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_title_bar(slide, data["day"], data["title"])

    question_text = "  •  ".join(data["questions"])
    q_box = slide.shapes.add_textbox(Inches(0.45), Inches(1.15), Inches(9.1), Inches(0.45))
    q_tf = q_box.text_frame
    q_tf.word_wrap = True
    p = q_tf.paragraphs[0]
    run = p.add_run()
    run.text = question_text
    set_run_font(run, size=Pt(11), bold=True, color=SLATE)

    add_section_heading(slide, "Key Points & Takeaways", Inches(1.62))
    add_bullets(slide, data["key_points"], Inches(1.95), Inches(2.55), font_size=Pt(11.5))

    add_section_heading(slide, "Reflections", Inches(4.62))
    add_reflection_panel(slide, data["morning"], data["evening"], Inches(4.95))


def main():
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)

    for slide_data in SLIDES:
        build_slide(prs, slide_data)

    prs.save(OUTPUT_PATH)
    print(f"Saved: {OUTPUT_PATH}")


if __name__ == "__main__":
    main()
