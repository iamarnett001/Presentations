"""Generate Pure The Journey review slides for Days 35–37."""

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

OUTPUT_PATH = "/workspace/Pure_The_Journey_Days_35-37_Review.pptx"
ASSETS_DIR = Path(__file__).parent / "assets" / "olympic-np"

NAVY = RGBColor(0x1A, 0x2E, 0x4A)
SLATE = RGBColor(0x3D, 0x4F, 0x5F)
ACCENT = RGBColor(0x8B, 0x6B, 0x3D)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_BG = RGBColor(0xF7, 0xF4, 0xEE)
BOX_BORDER = RGBColor(0xD8, 0xCE, 0xBC)
MUTED = RGBColor(0x6B, 0x7C, 0x8C)

SLIDES = [
    {
        "day": "Day 35",
        "title": "Choose Vulnerability",
        "image": "hurricane-ridge.jpg",
        "image_caption": "Olympic National Park — Hurricane Ridge",
        "questions": [
            "Why is it so difficult to be vulnerable?",
            "How does vulnerability connect me with grace?",
        ],
        "sections": [
            {
                "heading": "Lift Your Gates",
                "bullets": [
                    "Psalm 24:3–7 — clean hands and a pure heart open the way for God to fight your battles.",
                    "Vulnerability means “able to be wounded” (Latin vulnus). Heart “cataracts” block vision and keep God out.",
                ],
            },
            {
                "heading": "Why the Enemy Wants You Closed",
                "bullets": [
                    "Fear, isolation, and shame limit God’s reach, bury wounds, and shrink your impact.",
                    "God designed vulnerability for His glory and greater grace (Eric Demeter).",
                ],
            },
            {
                "heading": "Tools & Open Hearts",
                "bullets": [
                    "Surrender pain, get a battle buddy, name feelings, ask for help with purity, explore wounds beneath struggles.",
                    "2 Corinthians 6:11 — vulnerability brings depth, security in God, wisdom, and authentic pursuit of purity.",
                ],
            },
        ],
        "morning": [
            "Meditate on building heavy defensive gates when impurity makes you feel unsafe.",
            "Journal: Draw your “cataracta.” Note when and why you use them (rejection, misunderstanding, shame).",
        ],
        "evening": [
            "Read the devotional aloud.",
            "Journal: Write “vulnerable” and list benefits (God’s protection, grace, following Jesus).",
            "Reflect: How does being vulnerable make you more like Jesus?",
        ],
    },
    {
        "day": "Day 36",
        "title": "Positive Boundaries",
        "image": "hoh-rainforest.jpg",
        "image_caption": "Olympic National Park — Hoh Rainforest",
        "questions": [
            "How is filling up your spiritual tank related to purity?",
            "How do positive boundaries bring a full life?",
        ],
        "sections": [
            {
                "heading": "Keep Your Tank Full",
                "bullets": [
                    "Jesus came to give life in all its fullness (John 10:10); Satan preys on empty spaces.",
                    "Positive boundaries = intentional actions you WILL take to fill your soul.",
                    "Green pastures, rumination on God’s word, and daily first/last 20 minutes with God.",
                ],
            },
            {
                "heading": "Don't Stay Empty",
                "bullets": [
                    "Luke 11:24–26 — a swept-clean but empty house attracts evil; a full soul is best protected.",
                    "From Dave: loneliness was the #1 feeling before acting out — fill relationally with friends who know you.",
                ],
            },
            {
                "heading": "Your Positive Boundaries",
                "bullets": [
                    "Examples: spiritual conversations, nature, art/journaling, serving, learning, exercise, healthy cooking.",
                    "Fill up before the gauge hits half empty so you have reserve for testing (Psalm 37:4; Psalm 23).",
                ],
            },
        ],
        "morning": [
            "Meditate: “Like a house brimming with life and light, the soul is best protected when it is full.”",
            "Journal: Positive boundaries celebrate beauty, deepen relationships, grow talents, or rest your soul.",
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
        "image": "olympic-coast.jpg",
        "image_caption": "Olympic National Park — Pacific Coast",
        "questions": [
            "How does a pure life transform into a legacy?",
            "What type of lifestyle will lead to sustained victory?",
        ],
        "sections": [
            {
                "heading": "Purity Is a Path",
                "bullets": [
                    "Psalm 119:9–10 — purity is a lifelong process, not a one-time event.",
                    "Extended freedom costs continual acknowledgment of weakness; pride invites relapse.",
                ],
            },
            {
                "heading": "Four Pillars of Legacy",
                "bullets": [
                    "Learning (God’s word), Loving (true intimacy), Limits (spacious freedom), Lavish (abundant life).",
                    "Invest in relationships where you are fully known and others feel safe to be fully known.",
                ],
            },
            {
                "heading": "Stay Vigilant",
                "bullets": [
                    "Legacy = learning from the past, living in the present, building for the future.",
                    "Don’t take the plunge: dormant neuropathways can reactivate with a “little thrill.”",
                ],
            },
        ],
        "morning": [
            "Meditate: Your purity legacy redeems others and yourself through learning, loving, limiting, and a lavish lifestyle.",
            "Journal: Write a legacy statement — how will your example help others maintain a pure heart?",
        ],
        "evening": [
            "Read the lesson aloud.",
            "Journal: Under Learning, Loving, Limits, and Lavish Lifestyle, write lifetime practices for each.",
        ],
    },
]


def set_run_font(run, *, size=Pt(14), bold=False, color=SLATE, name="Calibri"):
    run.font.name = name
    run.font.size = size
    run.font.bold = bold
    run.font.color.rgb = color


def add_rounded_box(slide, left, top, width, height, fill=LIGHT_BG, line=BOX_BORDER):
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    box.fill.solid()
    box.fill.fore_color.rgb = fill
    box.line.color.rgb = line
    box.line.width = Pt(1)
    return box


def add_title_bar(slide, day, title):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(10), Inches(0.82))
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()

    box = slide.shapes.add_textbox(Inches(0.4), Inches(0.1), Inches(6.2), Inches(0.62))
    tf = box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = f"{day}: {title}"
    set_run_font(run, size=Pt(26), bold=True, color=WHITE)


def add_section_heading(slide, text, left, top, width):
    box = slide.shapes.add_textbox(left, top, width, Inches(0.28))
    tf = box.text_frame
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = text
    set_run_font(run, size=Pt(15), bold=True, color=ACCENT)


def add_bullets_to_frame(text_frame, items, *, font_size=Pt(10.5), bullet_prefix="• "):
    text_frame.clear()
    text_frame.word_wrap = True
    text_frame.margin_left = Inches(0.08)
    text_frame.margin_right = Inches(0.06)
    text_frame.margin_top = Inches(0.04)
    text_frame.margin_bottom = Inches(0.04)

    for idx, item in enumerate(items):
        p = text_frame.paragraphs[0] if idx == 0 else text_frame.add_paragraph()
        p.level = 0
        p.space_after = Pt(6)
        p.space_before = Pt(2)
        run = p.add_run()
        run.text = f"{bullet_prefix}{item}"
        set_run_font(run, size=font_size, color=SLATE)


def add_content_box(slide, heading, bullets, left, top, width, height):
    add_rounded_box(slide, left, top, width, height)
    heading_box = slide.shapes.add_textbox(left + Inches(0.12), top + Inches(0.08), width - Inches(0.24), Inches(0.22))
    p = heading_box.text_frame.paragraphs[0]
    run = p.add_run()
    run.text = heading
    set_run_font(run, size=Pt(11.5), bold=True, color=NAVY)

    body_box = slide.shapes.add_textbox(
        left + Inches(0.12),
        top + Inches(0.3),
        width - Inches(0.24),
        height - Inches(0.38),
    )
    add_bullets_to_frame(body_box.text_frame, bullets)


def add_reflection_box(slide, title, items, left, top, width, height):
    add_rounded_box(slide, left, top, width, height, fill=WHITE)
    title_box = slide.shapes.add_textbox(left + Inches(0.12), top + Inches(0.1), width - Inches(0.24), Inches(0.22))
    p = title_box.text_frame.paragraphs[0]
    run = p.add_run()
    run.text = title
    set_run_font(run, size=Pt(12), bold=True, color=NAVY)

    body_box = slide.shapes.add_textbox(
        left + Inches(0.12),
        top + Inches(0.34),
        width - Inches(0.24),
        height - Inches(0.42),
    )
    add_bullets_to_frame(body_box.text_frame, items, font_size=Pt(10))


def add_image_panel(slide, image_path, caption, left, top, width, height):
    slide.shapes.add_picture(str(image_path), left, top, width=width, height=height)

    frame = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        left,
        top + height - Inches(0.34),
        width,
        Inches(0.34),
    )
    frame.fill.solid()
    frame.fill.fore_color.rgb = RGBColor(0x1A, 0x2E, 0x4A)
    frame.fill.transparency = 0.25
    frame.line.fill.background()

    cap_box = slide.shapes.add_textbox(left + Inches(0.08), top + height - Inches(0.3), width - Inches(0.16), Inches(0.24))
    p = cap_box.text_frame.paragraphs[0]
    run = p.add_run()
    run.text = caption
    set_run_font(run, size=Pt(8.5), bold=False, color=WHITE)


def build_slide(prs, data):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_title_bar(slide, data["day"], data["title"])

    question_text = "   •   ".join(data["questions"])
    q_box = slide.shapes.add_textbox(Inches(0.4), Inches(0.92), Inches(6.15), Inches(0.38))
    q_tf = q_box.text_frame
    q_tf.word_wrap = True
    p = q_tf.paragraphs[0]
    run = p.add_run()
    run.text = question_text
    set_run_font(run, size=Pt(10.5), bold=True, color=SLATE)

    image_path = ASSETS_DIR / data["image"]
    add_image_panel(
        slide,
        image_path,
        data["image_caption"],
        Inches(6.72),
        Inches(0.92),
        Inches(2.88),
        Inches(2.55),
    )

    add_section_heading(slide, "Key Points & Takeaways", Inches(0.4), Inches(1.38), Inches(6.15))

    content_left = Inches(0.4)
    content_width = Inches(6.15)
    box_height = Inches(1.02)
    box_gap = Inches(0.14)
    current_top = Inches(1.72)

    for section in data["sections"]:
        add_content_box(
            slide,
            section["heading"],
            section["bullets"],
            content_left,
            current_top,
            content_width,
            box_height,
        )
        current_top += box_height + box_gap

    reflections_top = Inches(5.18)
    add_section_heading(slide, "Reflections", Inches(0.4), Inches(4.86), Inches(9.2))

    reflection_width = Inches(4.42)
    reflection_height = Inches(1.95)
    reflection_gap = Inches(0.26)

    add_reflection_box(
        slide,
        "Morning Reflection",
        data["morning"],
        Inches(0.4),
        reflections_top,
        reflection_width,
        reflection_height,
    )
    add_reflection_box(
        slide,
        "Evening Reflection",
        data["evening"],
        Inches(0.4) + reflection_width + reflection_gap,
        reflections_top,
        reflection_width,
        reflection_height,
    )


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
