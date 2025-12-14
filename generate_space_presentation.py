#!/usr/bin/env python3
"""
Space Presentation Generator for Kids
Creates an engaging PowerPoint presentation about space for 10-year-olds
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor

def create_space_presentation():
    """Generate a space-themed presentation for children"""

    # Create presentation object
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)

    # Define color scheme
    DARK_BLUE = RGBColor(0, 4, 40)  # Dark space blue
    LIGHT_TEXT = RGBColor(255, 255, 255)  # White
    GOLD = RGBColor(255, 215, 0)  # Gold
    LIGHT_BLUE = RGBColor(135, 206, 250)  # Light sky blue
    PURPLE = RGBColor(138, 43, 226)  # Blue violet

    # ========== SLIDE 1: Title Slide ==========
    slide1 = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout

    # Add dark background
    background = slide1.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = DARK_BLUE

    # Title
    title_box = slide1.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(1.5))
    title_frame = title_box.text_frame
    title_frame.text = "Exploring Space 🚀"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(72)
    title_para.font.bold = True
    title_para.font.color.rgb = GOLD
    title_para.alignment = PP_ALIGN.CENTER

    # Subtitle
    subtitle_box = slide1.shapes.add_textbox(Inches(1), Inches(4.2), Inches(8), Inches(1))
    subtitle_frame = subtitle_box.text_frame
    subtitle_frame.text = "An Amazing Journey Through the Universe!"
    subtitle_para = subtitle_frame.paragraphs[0]
    subtitle_para.font.size = Pt(32)
    subtitle_para.font.color.rgb = LIGHT_TEXT
    subtitle_para.alignment = PP_ALIGN.CENTER

    # Decorative emojis
    emoji_box = slide1.shapes.add_textbox(Inches(1), Inches(5.5), Inches(8), Inches(1))
    emoji_frame = emoji_box.text_frame
    emoji_frame.text = "✨ 🌟 ⭐ 💫 ⭐ 🌟 ✨"
    emoji_para = emoji_frame.paragraphs[0]
    emoji_para.font.size = Pt(40)
    emoji_para.alignment = PP_ALIGN.CENTER

    # ========== SLIDE 2: Our Solar System ==========
    slide2 = prs.slides.add_slide(prs.slide_layouts[6])

    # Background
    background = slide2.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = DARK_BLUE

    # Title
    title_box = slide2.shapes.add_textbox(Inches(1), Inches(0.5), Inches(8), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "Our Solar System 🌌"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(48)
    title_para.font.bold = True
    title_para.font.color.rgb = GOLD
    title_para.alignment = PP_ALIGN.CENTER

    # Content box
    content_box = slide2.shapes.add_textbox(Inches(1), Inches(1.5), Inches(8), Inches(5))
    text_frame = content_box.text_frame
    text_frame.word_wrap = True

    # Main fact
    p = text_frame.paragraphs[0]
    p.text = "Our solar system has 8 amazing planets orbiting the Sun!"
    p.font.size = Pt(24)
    p.font.color.rgb = LIGHT_TEXT
    p.alignment = PP_ALIGN.CENTER
    p.space_after = Pt(20)

    # Planet facts
    facts = [
        "☀️ The Sun - 109 times wider than Earth!",
        "🪐 Saturn - Has beautiful rings made of ice and rock",
        "🌍 Earth - The only planet with life we know of!",
        "🔴 Mars - The Red Planet, may have had water!",
        "🌊 Jupiter - The biggest planet, has a giant storm!"
    ]

    for fact in facts:
        p = text_frame.add_paragraph()
        p.text = fact
        p.font.size = Pt(22)
        p.font.color.rgb = LIGHT_TEXT
        p.space_after = Pt(12)
        p.level = 0

    # Fun fact box
    fun_fact_box = slide2.shapes.add_textbox(Inches(1.5), Inches(5.8), Inches(7), Inches(1))
    fun_frame = fun_fact_box.text_frame
    fun_para = fun_frame.paragraphs[0]
    fun_para.text = "🤯 Mind-Blowing: You could fit 1,300 Earths inside Jupiter!"
    fun_para.font.size = Pt(20)
    fun_para.font.bold = True
    fun_para.font.color.rgb = GOLD
    fun_para.alignment = PP_ALIGN.CENTER

    # ========== SLIDE 3: The Moon ==========
    slide3 = prs.slides.add_slide(prs.slide_layouts[6])

    # Background
    background = slide3.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = DARK_BLUE

    # Title
    title_box = slide3.shapes.add_textbox(Inches(1), Inches(0.5), Inches(8), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "The Moon 🌙"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(48)
    title_para.font.bold = True
    title_para.font.color.rgb = GOLD
    title_para.alignment = PP_ALIGN.CENTER

    # Moon emoji large
    moon_box = slide3.shapes.add_textbox(Inches(4), Inches(1.5), Inches(2), Inches(1))
    moon_frame = moon_box.text_frame
    moon_para = moon_frame.paragraphs[0]
    moon_para.text = "🌕"
    moon_para.font.size = Pt(100)
    moon_para.alignment = PP_ALIGN.CENTER

    # Content
    content_box = slide3.shapes.add_textbox(Inches(1), Inches(3), Inches(8), Inches(3))
    text_frame = content_box.text_frame

    moon_facts = [
        "⭐ The Moon is Earth's only natural satellite",
        "⭐ It takes 27 days to orbit around Earth",
        "⭐ 12 astronauts have walked on the Moon!",
        "⭐ The Moon has no atmosphere, so there's no weather",
        "⭐ The same side of the Moon always faces Earth"
    ]

    for i, fact in enumerate(moon_facts):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        p.text = fact
        p.font.size = Pt(22)
        p.font.color.rgb = LIGHT_TEXT
        p.space_after = Pt(10)

    # Fun fact
    fun_box = slide3.shapes.add_textbox(Inches(1), Inches(5.8), Inches(8), Inches(1.2))
    fun_frame = fun_box.text_frame
    fun_para = fun_frame.paragraphs[0]
    fun_para.text = "🌙 Cool Fact: Your footprints would last millions of years on the Moon because there's no wind to blow them away!"
    fun_para.font.size = Pt(18)
    fun_para.font.bold = True
    fun_para.font.color.rgb = LIGHT_BLUE
    fun_para.alignment = PP_ALIGN.CENTER

    # ========== SLIDE 4: Stars and Constellations ==========
    slide4 = prs.slides.add_slide(prs.slide_layouts[6])

    # Background
    background = slide4.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = DARK_BLUE

    # Title
    title_box = slide4.shapes.add_textbox(Inches(1), Inches(0.5), Inches(8), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "Stars and Constellations ⭐"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(48)
    title_para.font.bold = True
    title_para.font.color.rgb = GOLD
    title_para.alignment = PP_ALIGN.CENTER

    # Intro
    intro_box = slide4.shapes.add_textbox(Inches(1), Inches(1.5), Inches(8), Inches(0.8))
    intro_frame = intro_box.text_frame
    intro_para = intro_frame.paragraphs[0]
    intro_para.text = "Stars are giant balls of burning gas that produce light and heat!"
    intro_para.font.size = Pt(24)
    intro_para.font.color.rgb = LIGHT_TEXT
    intro_para.alignment = PP_ALIGN.CENTER

    # Star facts
    content_box = slide4.shapes.add_textbox(Inches(1.5), Inches(2.5), Inches(7), Inches(3))
    text_frame = content_box.text_frame

    star_facts = [
        "🌟 Our Sun is a medium-sized star",
        "🌟 The closest star to Earth (besides the Sun) is 4.2 light-years away",
        "🌟 Constellations are patterns of stars in the sky",
        "🌟 Famous constellations: Orion, Big Dipper, Ursa Major",
        "🌟 There are more stars in the universe than grains of sand on all Earth's beaches!"
    ]

    for i, fact in enumerate(star_facts):
        if i == 0:
            p = text_frame.paragraphs[0]
        else:
            p = text_frame.add_paragraph()
        p.text = fact
        p.font.size = Pt(20)
        p.font.color.rgb = LIGHT_TEXT
        p.space_after = Pt(12)

    # Fun fact
    fun_box = slide4.shapes.add_textbox(Inches(1), Inches(5.5), Inches(8), Inches(1.3))
    fun_frame = fun_box.text_frame
    fun_para = fun_frame.paragraphs[0]
    fun_para.text = "✨ Amazing: When you look at stars, you're seeing light that started traveling years ago. You're literally looking back in time!"
    fun_para.font.size = Pt(19)
    fun_para.font.bold = True
    fun_para.font.color.rgb = PURPLE
    fun_para.alignment = PP_ALIGN.CENTER

    # Decorative stars
    stars_box = slide4.shapes.add_textbox(Inches(1), Inches(6.5), Inches(8), Inches(0.7))
    stars_frame = stars_box.text_frame
    stars_para = stars_frame.paragraphs[0]
    stars_para.text = "✨ ⭐ 🌟 💫 ⭐ ✨"
    stars_para.font.size = Pt(40)
    stars_para.alignment = PP_ALIGN.CENTER

    # ========== SLIDE 5: Space Exploration ==========
    slide5 = prs.slides.add_slide(prs.slide_layouts[6])

    # Background
    background = slide5.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = DARK_BLUE

    # Title
    title_box = slide5.shapes.add_textbox(Inches(1), Inches(0.5), Inches(8), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "Space Exploration 🚀"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(48)
    title_para.font.bold = True
    title_para.font.color.rgb = GOLD
    title_para.alignment = PP_ALIGN.CENTER

    # Intro
    intro_box = slide5.shapes.add_textbox(Inches(1), Inches(1.5), Inches(8), Inches(0.6))
    intro_frame = intro_box.text_frame
    intro_para = intro_frame.paragraphs[0]
    intro_para.text = "Humans have done amazing things exploring space!"
    intro_para.font.size = Pt(26)
    intro_para.font.color.rgb = LIGHT_TEXT
    intro_para.alignment = PP_ALIGN.CENTER

    # Three achievement boxes
    achievements = [
        ("🛰️", "International Space Station", "Astronauts live and work in space, orbiting Earth every 90 minutes!"),
        ("🔴", "Mars Rovers", "Robots like Curiosity and Perseverance are exploring the Red Planet right now!"),
        ("🌕", "Moon Landing", "In 1969, Neil Armstrong became the first human to walk on the Moon!")
    ]

    y_pos = 2.3
    for emoji, title, desc in achievements:
        # Emoji
        emoji_box = slide5.shapes.add_textbox(Inches(1.5), Inches(y_pos), Inches(1), Inches(0.6))
        emoji_frame = emoji_box.text_frame
        emoji_para = emoji_frame.paragraphs[0]
        emoji_para.text = emoji
        emoji_para.font.size = Pt(50)
        emoji_para.alignment = PP_ALIGN.CENTER

        # Title
        title_box = slide5.shapes.add_textbox(Inches(2.7), Inches(y_pos), Inches(6), Inches(0.4))
        title_frame = title_box.text_frame
        title_para = title_frame.paragraphs[0]
        title_para.text = title
        title_para.font.size = Pt(24)
        title_para.font.bold = True
        title_para.font.color.rgb = LIGHT_BLUE

        # Description
        desc_box = slide5.shapes.add_textbox(Inches(2.7), Inches(y_pos + 0.4), Inches(6), Inches(0.6))
        desc_frame = desc_box.text_frame
        desc_para = desc_frame.paragraphs[0]
        desc_para.text = desc
        desc_para.font.size = Pt(18)
        desc_para.font.color.rgb = LIGHT_TEXT

        y_pos += 1.2

    # Final fun fact
    fun_box = slide5.shapes.add_textbox(Inches(1), Inches(6), Inches(8), Inches(1))
    fun_frame = fun_box.text_frame
    fun_para = fun_frame.paragraphs[0]
    fun_para.text = "🚀 Exciting Future: NASA plans to send humans back to the Moon and eventually to Mars. Maybe YOU will be one of them!"
    fun_para.font.size = Pt(19)
    fun_para.font.bold = True
    fun_para.font.color.rgb = GOLD
    fun_para.alignment = PP_ALIGN.CENTER

    # Save presentation
    output_file = 'space_slideshow.pptx'
    prs.save(output_file)
    print(f"✅ Presentation created successfully: {output_file}")
    print(f"📊 Total slides: 5")
    print(f"🎨 Theme: Space exploration for kids")
    print(f"📝 The file can be opened in PowerPoint, Keynote, or Google Slides!")

if __name__ == "__main__":
    create_space_presentation()
