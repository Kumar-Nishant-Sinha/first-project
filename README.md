from pptx import Presentation
from pptx.util import Inches

# Create a presentation
prs = Presentation()

# Define slide titles and contents
slides_content = [
    ("Cultural Impact of the Internet on Language and Communication", 
     "Presented by: [Your Name]\nCourse: B.Tech – [Your Branch]\nDate: [Insert Date]"),

    ("Introduction", 
     "- Internet = Major global communication tool\n- Affects how we speak, write, and interact\n- Brings cultures together, changes how we use language"),

    ("Language Evolution", 
     "- Rise of internet slang: LOL, BRB, IDK\n- Mixing languages (e.g., Hinglish, Spanglish)\n- Emojis = new “digital language”\n- Auto-correct and predictive text shaping how we type"),

    ("Communication Changes", 
     "- From formal writing → casual, fast communication\n- Short-form content: tweets, reels, memes\n- More visual communication: GIFs, emojis, videos\n- Real-time and asynchronous modes: Zoom, WhatsApp, Email"),

    ("Cultural Influence", 
     "- Faster cross-cultural interaction\n- Global trends affect local language (e.g., “vibe,” “flex”)\n- Internet communities create new subcultures (gaming, fandoms)\n- Potential loss of local languages due to English dominance"),

    ("Challenges", 
     "- Miscommunication due to cultural/language gaps\n- Internet slang not understood by all age groups\n- Risk of losing linguistic diversity\n- Spread of stereotypes or misinformation"),

    ("Conclusion", 
     "- The internet is reshaping how we use language\n- It connects cultures but also challenges them\n- As future engineers, understanding this impact helps in global teamwork and communication"),

    ("Thank You", 
     "Questions?\n“Language is not just spoken—it’s tweeted, snapped, and shared.”")
]

# Add slides to the presentation
for title, content in slides_content:
    slide_layout = prs.slide_layouts[1]  # Title and Content layout
    slide = prs.slides.add_slide(slide_layout)
    title_placeholder = slide.shapes.title
    content_placeholder = slide.placeholders[1]
    title_placeholder.text = title
    content_placeholder.text = content

# Save the presentation
pptx_filename = "Cultural_Impact_of_Internet_on_Language_and_Communication.pptx"
prs.save(pptx_filename)
print(f"Presentation saved as '{pptx_filename}'")
