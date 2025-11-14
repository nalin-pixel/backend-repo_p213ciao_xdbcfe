import os
import io
from datetime import datetime
from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse, JSONResponse

app = FastAPI()

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

@app.get("/")
def read_root():
    return {"message": "Hello from FastAPI Backend!"}

@app.get("/api/hello")
def hello():
    return {"message": "Hello from the backend API!"}

@app.get("/test")
def test_database():
    """Test endpoint to check if database is available and accessible"""
    response = {
        "backend": "✅ Running",
        "database": "❌ Not Available",
        "database_url": None,
        "database_name": None,
        "connection_status": "Not Connected",
        "collections": []
    }
    
    try:
        # Try to import database module
        from database import db
        
        if db is not None:
            response["database"] = "✅ Available"
            response["database_url"] = "✅ Configured"
            response["database_name"] = db.name if hasattr(db, 'name') else "✅ Connected"
            response["connection_status"] = "Connected"
            
            # Try to list collections to verify connectivity
            try:
                collections = db.list_collection_names()
                response["collections"] = collections[:10]  # Show first 10 collections
                response["database"] = "✅ Connected & Working"
            except Exception as e:
                response["database"] = f"⚠️  Connected but Error: {str(e)[:50]}"
        else:
            response["database"] = "⚠️  Available but not initialized"
            
    except ImportError:
        response["database"] = "❌ Database module not found (run enable-database first)"
    except Exception as e:
        response["database"] = f"❌ Error: {str(e)[:50]}"
    
    # Check environment variables
    import os
    response["database_url"] = "✅ Set" if os.getenv("DATABASE_URL") else "❌ Not Set"
    response["database_name"] = "✅ Set" if os.getenv("DATABASE_NAME") else "❌ Not Set"
    
    return response


# ----------------------------
# PowerPoint generation
# ----------------------------
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor


def _add_title_slide(prs: Presentation, title: str, subtitle: str):
    slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(slide_layout)
    slide.shapes.title.text = title
    slide.placeholders[1].text = subtitle

    # Style title
    title_tf = slide.shapes.title.text_frame
    title_tf.paragraphs[0].font.size = Pt(48)
    title_tf.paragraphs[0].font.bold = True

    sub_tf = slide.placeholders[1].text_frame
    sub_tf.paragraphs[0].font.size = Pt(20)
    sub_tf.paragraphs[0].font.italic = True
    return slide


def _add_bullets_slide(prs: Presentation, heading: str, bullets: list[str]):
    slide_layout = prs.slide_layouts[1]  # Title + Content
    slide = prs.slides.add_slide(slide_layout)
    slide.shapes.title.text = heading

    body = slide.shapes.placeholders[1].text_frame
    body.clear()
    for i, b in enumerate(bullets):
        p = body.add_paragraph() if i > 0 else body.paragraphs[0]
        p.text = b
        p.level = 0
        p.font.size = Pt(20)
    return slide


def _add_two_content_slide(prs: Presentation, heading: str, left_title: str, left: list[str], right_title: str, right: list[str]):
    slide_layout = prs.slide_layouts[3]  # Two Content
    slide = prs.slides.add_slide(slide_layout)
    slide.shapes.title.text = heading

    # Left box
    left_box = slide.shapes.placeholders[1].text_frame
    left_box.clear()
    left_title_p = left_box.paragraphs[0]
    left_title_p.text = left_title
    left_title_p.font.bold = True
    left_title_p.font.size = Pt(22)
    for item in left:
        p = left_box.add_paragraph()
        p.text = item
        p.level = 1
        p.font.size = Pt(18)

    # Right box
    right_box = slide.shapes.placeholders[2].text_frame
    right_box.clear()
    right_title_p = right_box.paragraphs[0]
    right_title_p.text = right_title
    right_title_p.font.bold = True
    right_title_p.font.size = Pt(22)
    for item in right:
        p = right_box.add_paragraph()
        p.text = item
        p.level = 1
        p.font.size = Pt(18)
    return slide


def _add_quote_slide(prs: Presentation, quote: str, attribution: str):
    slide_layout = prs.slide_layouts[5]  # Title Only
    slide = prs.slides.add_slide(slide_layout)
    slide.shapes.title.text = "Reflection"

    left = Inches(1)
    top = Inches(2)
    width = Inches(8)
    height = Inches(3)
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = f"“{quote}”"
    p.font.size = Pt(28)
    p.font.italic = True
    p.alignment = PP_ALIGN.CENTER

    p2 = tf.add_paragraph()
    p2.text = f"— {attribution}"
    p2.font.size = Pt(18)
    p2.alignment = PP_ALIGN.RIGHT
    return slide


def _apply_theme_colors(prs: Presentation):
    # Subtle global styling by adjusting first slide background shape colors, bullets font, etc.
    # python-pptx doesn't support full theme editing; we'll add a footer and consistent accent color.
    accent = RGBColor(25, 62, 99)  # deep blue
    for slide in prs.slides:
        # Footer bar
        left = Inches(0)
        top = Inches(6.7)
        width = Inches(10)
        height = Inches(0.4)
        shape = slide.shapes.add_shape(1, left, top, width, height)  # 1=MSO_SHAPE.RECTANGLE
        fill = shape.fill
        fill.solid()
        fill.fore_color.rgb = accent
        shape.line.fill.background()
        # Footer text (date)
        tx = slide.shapes.add_textbox(Inches(0.3), Inches(6.72), Inches(9.4), Inches(0.35))
        tf = tx.text_frame
        tf.clear()
        p = tf.paragraphs[0]
        p.text = f"Holocaust Study | Generated {datetime.utcnow().strftime('%b %d, %Y')}"
        p.font.size = Pt(12)
        p.font.color.rgb = RGBColor(255, 255, 255)
    return prs


def build_holocaust_presentation() -> bytes:
    prs = Presentation()
    # Title slide
    _add_title_slide(
        prs,
        title="The Holocaust (Shoah)",
        subtitle="Historical Overview, Key Facts, and Enduring Lessons"
    )

    # Agenda / Overview
    _add_bullets_slide(
        prs,
        heading="Overview",
        bullets=[
            "What was the Holocaust?",
            "Historical background",
            "Timeline and key events",
            "Perpetrators, victims, and bystanders",
            "Resistance and rescue",
            "Aftermath and remembrance",
            "Lessons for today",
        ],
    )

    # Background
    _add_bullets_slide(
        prs,
        heading="Background",
        bullets=[
            "1933–1945: Systematic, state-sponsored persecution and murder of six million Jews by Nazi Germany and its collaborators.",
            "Targeted groups also included Roma and Sinti, people with disabilities, Poles, Soviet prisoners of war, and others.",
            "Rooted in antisemitism, racist ideology, authoritarianism, and wartime radicalization.",
        ],
    )

    # Timeline
    _add_bullets_slide(
        prs,
        heading="Timeline (selected)",
        bullets=[
            "1933: Hitler becomes Chancellor; first concentration camps established.",
            "1935: Nuremberg Laws strip Jews of citizenship.",
            "1938: Kristallnacht (Night of Broken Glass).",
            "1939–1941: Ghettos, mass shootings by Einsatzgruppen in the East.",
            "1942: Wannsee Conference and the so‑called 'Final Solution.'",
            "1942–1945: Deportations to death camps (Auschwitz‑Birkenau, Treblinka, Sobibor, etc.).",
            "1945: Liberation by Allied forces; evidence reveals the scale of genocide.",
        ],
    )

    # Ghettos and Camps vs. Resistance
    _add_two_content_slide(
        prs,
        heading="Ghettos, Camps, and Resistance",
        left_title="Ghettos & Camps",
        left=[
            "Ghettos used to isolate and exploit Jewish communities (e.g., Warsaw).",
            "Concentration camps for detention, forced labor, and terror.",
            "Extermination camps designed for mass murder.",
        ],
        right_title="Resistance & Rescue",
        right=[
            "Spiritual and cultural resistance inside ghettos and camps.",
            "Armed uprisings (e.g., Warsaw Ghetto Uprising, 1943).",
            "Rescue efforts by individuals and networks (e.g., Righteous Among the Nations).",
        ],
    )

    # Perpetrators, victims, bystanders
    _add_two_content_slide(
        prs,
        heading="Perpetrators, Victims, Bystanders",
        left_title="Perpetrators",
        left=[
            "Nazi leadership and party apparatus.",
            "SS, Gestapo, police battalions, collaborators.",
            "Bureaucracies enabling persecution and deportation.",
        ],
        right_title="Victims & Bystanders",
        right=[
            "Primary target: Jews (approx. six million murdered).",
            "Also targeted: Roma and Sinti, disabled, political opponents, LGBTQ+ individuals, others.",
            "Bystanders varied from indifference and fear to occasional aid.",
        ],
    )

    # Testimony / Quote
    _add_quote_slide(
        prs,
        quote="For the dead and the living, we must bear witness.",
        attribution="Elie Wiesel",
    )

    # Aftermath
    _add_bullets_slide(
        prs,
        heading="Aftermath",
        bullets=[
            "Displaced persons and shattered communities across Europe.",
            "Nuremberg Trials prosecute leading perpetrators.",
            "United Nations adopts Universal Declaration of Human Rights (1948).",
            "Convention on the Prevention and Punishment of the Crime of Genocide (1948).",
        ],
    )

    # Remembrance & Education
    _add_bullets_slide(
        prs,
        heading="Remembrance & Education",
        bullets=[
            "Museums, memorials, and days of remembrance worldwide.",
            "Documentation, archives, and survivor testimonies.",
            "Combating antisemitism and all forms of hatred today.",
        ],
    )

    # Sources / Further Learning
    _add_bullets_slide(
        prs,
        heading="Sources & Further Learning",
        bullets=[
            "United States Holocaust Memorial Museum (ushmm.org)",
            "Yad Vashem (yadvashem.org)",
            "Arolsen Archives (arolsen-archives.org)",
            "Shoah Foundation (sfi.usc.edu)",
        ],
    )

    # Closing
    _add_bullets_slide(
        prs,
        heading="Key Lessons",
        bullets=[
            "Human rights and the rule of law must be actively defended.",
            "Hate ideologies can escalate rapidly under enabling conditions.",
            "Education, remembrance, and moral courage are essential safeguards.",
        ],
    )

    _apply_theme_colors(prs)

    bio = io.BytesIO()
    prs.save(bio)
    bio.seek(0)
    return bio.read()


@app.get("/api/ppt/holocaust")
def get_holocaust_presentation():
    try:
        data = build_holocaust_presentation()
        filename = f"Holocaust_Presentation_{datetime.utcnow().strftime('%Y%m%d')}.pptx"
        return StreamingResponse(
            io.BytesIO(data),
            media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            headers={
                "Content-Disposition": f"attachment; filename={filename}"
            },
        )
    except Exception as e:
        return JSONResponse(status_code=500, content={"error": str(e)})


if __name__ == "__main__":
    import uvicorn
    port = int(os.getenv("PORT", 8000))
    uvicorn.run(app, host="0.0.0.0", port=port)
