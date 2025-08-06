import fitz  # PyMuPDF
import json
import base64
import os
from groq import Groq
from langchain_groq import ChatGroq
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import MSO_ANCHOR
from pptx.dml.color import RGBColor
import streamlit as st
api_key = st.secrets["GROQ_API_KEY1"]
# Initialize LLM - make sure to use the same API key as main app
def get_llm(api_key):
    return ChatGroq(
        groq_api_key=api_key,
        model_name="llama-3.3-70b-versatile"
    )

def load_pdf_with_pymupdf(file_path: str) -> str:
    """Load PDF content using PyMuPDF"""
    doc = fitz.open(file_path)
    full_text = ""
    for page in doc:
        full_text += page.get_text() + "\n"
    doc.close()
    return full_text

def summarize_pdf(text: str, api_key: str):
    """Summarize PDF content for presentation use"""
    llm = get_llm(api_key)
    prompt = (
        "Summarize this document for use in a presentation. Focus on key concepts, arguments, or sections.\n\n"
        f"{text[:12000]}"
    )
    pdf_summary = llm.predict(prompt).strip()
    return pdf_summary

def extract_images_from_pdf(pdf_path):
    """Extract images from PDF and save them"""
    print("Extracting images from PDF...")
    image_data = {}
    pdf_document = fitz.open(pdf_path)
    
    # Ensure output directory exists
    os.makedirs("output", exist_ok=True)
    
    for page_number in range(len(pdf_document)):
        page = pdf_document.load_page(page_number)
        image_list = page.get_images(full=True)
        
        for img_index, img in enumerate(image_list):
            xref = img[0]
            base_image = pdf_document.extract_image(xref)
            image_bytes = base_image["image"]
            image_filename = f"output/sdlc_image_page_{page_number + 1}_{img_index + 1}.png"
            
            with open(image_filename, "wb") as image_file:
                image_file.write(image_bytes)
                print(f"Image saved as {image_filename}")
                
                # Generate caption for the image
                try:
                    image_details = generate_caption(image_filename)
                    image_data[image_filename] = image_details
                except Exception as e:
                    print(f"Error generating caption for {image_filename}: {e}")
                    image_data[image_filename] = "Image extracted from PDF"

    # Save image data to JSON
    with open("output/Image_data.json", 'w') as json_file:
        json.dump(image_data, json_file, indent=4)

    return image_data

def generate_caption(uploaded_image):
    """Generate caption for extracted image using Groq Vision API"""
    try:
        # Use a separate API key for vision model if needed
        client = Groq(api_key=api_key)
        
        with open(uploaded_image, "rb") as image_file:
            base64_image = base64.urlsafe_b64encode(image_file.read()).decode('utf-8')

        chat_completion = client.chat.completions.create(
            messages=[
                {
                    "role": "user",
                    "content": [
                        {"type": "text", "text": "Generate a small caption for the image based on the information that it is extracted from a pdf. The caption generated should be one liner"},
                        {
                            "type": "image_url",
                            "image_url": {
                                "url": f"data:image/jpeg;base64,{base64_image}",
                            },
                        },
                    ],
                }
            ],
            model="meta-llama/llama-4-scout-17b-16e-instruct",
        )
        return chat_completion.choices[0].message.content
    except Exception as e:
        print(f"Error generating caption: {e}")
        return "Image extracted from PDF document"

def plan_slide_deck(summary, question, pdf_path, api_key):
    """Plan the slide deck structure"""
    llm = get_llm(api_key)
    
    # Extract images and get their details
    image_details = extract_images_from_pdf(pdf_path)
    
    # If no images extracted, use empty dict
    if not image_details:
        image_details = {}

    prompt = (
        "You are an expert presentation assistant.\n"
        "Based on the summary below, image details and the user's question, generate a slide plan.\n"
        "For each slide, return:\n"
        "- Slide Title\n"
        "- A short description of its content\n"
        "- Based on the image details decide whether a diagram or image is needed, if yes then Return the key of image details in response or return none.\n"
        f"Question: {question}\n\nSummary:\n{summary}\n\nImage details:\n{image_details}\n\n"
        
        "Also add a conclusion page at the end of the slide deck.\n"
        "Respond in JSON list format like:\n"
        '[{"title": "...", "desc": "...", "visual": "none or image_filename"}]'
    )
    
    response = llm.predict(prompt)
    print("LLM Response:", response)
    
    try:
        slides = json.loads(response)
    except Exception as e:
        print(f"Error parsing JSON: {e}")
        # Fallback slide structure
        slides = [
            {"title": "Introduction", "desc": "Overview of the topic", "visual": "none"},
            {"title": "Main Content", "desc": "Key points from the document", "visual": "none"},
            {"title": "Conclusion", "desc": "Summary and key takeaways", "visual": "none"}
        ]

    titles = [slide["title"] for slide in slides]
    visuals = [slide.get("visual", "none") for slide in slides]
    descriptions = [slide["desc"] for slide in slides]
    
    return {
        "slide_plan": titles, 
        "slide_visuals": visuals,
        "slide_desc": descriptions
    }

def generate_slide_content(summary, question, slide_plan, slide_visuals, slide_descriptions, api_key):
    """Generate content for each slide"""
    llm = get_llm(api_key)
    all_contents = []

    for i, title in enumerate(slide_plan):
        visual_hint = slide_visuals[i] if i < len(slide_visuals) else "none"
        description = slide_descriptions[i] if i < len(slide_descriptions) else ""

        prompt = (
            f"Create content for a PowerPoint slide titled: '{title}'\n"
            f"The slide should be based on the document summary: {summary}\n"
            f"Should be relevant to the user question: {question}\n"
            f"Slide description: {description}\n\n"
            "Make sure the content includes:\n"
            "- 3 to 6 concise bullet points (Just provide the title or maybe a one liner explanation only if required)\n\n"
            "Output format:\nTitle: <Slide Title>\nBullets:\n- Point 1\n- Point 2\n...\n"
        )

        response = llm.predict(prompt)
        all_contents.append(response.strip())

    return {"slides_content": all_contents}

def get_blank_layout(prs):
    """Get blank layout from presentation"""
    for layout in prs.slide_layouts:
        if layout.name.lower() == "blank":
            print("Blank Layout found")
            return layout
    return prs.slide_layouts[0]

def build_ppt(slides_content, slide_visuals):
    """Build the PowerPoint presentation"""
    slides = slides_content
    visuals = slide_visuals
    
    # Create output directory if it doesn't exist
    os.makedirs("output", exist_ok=True)
    
    # Try to use theme, fallback to default if not available
    try:
        if os.path.exists("Theme.pptx"):
            prs = Presentation("Theme.pptx")
        else:
            prs = Presentation()
    except:
        prs = Presentation()
    
    layout = get_blank_layout(prs)
    
    for i, slide_text in enumerate(slides):
        lines = [line.strip("-• \n") for line in slide_text.split("\n") if line.strip()]
        if not lines:
            continue

        title = lines[0].replace("Title:", "").strip()
        bullet_points_unparsed = [line for line in lines[1:] if not line.lower().startswith("title")]
        
        # Extract bullet points (skip "Bullets:" header if present)
        bullet_points = []
        for line in bullet_points_unparsed:
            if line.lower().startswith("bullets:"):
                continue
            bullet_points.append(line.strip("- "))
        
        slide = prs.slides.add_slide(layout)
        
        # Add title
        title_shape = slide.shapes.add_textbox(Inches(0.7), Inches(0.2), Inches(9), Inches(1))
        title_frame = title_shape.text_frame
        title_frame.text = title
        title_frame.paragraphs[0].font.size = Pt(28)
        title_frame.paragraphs[0].font.bold = True

        # Decide layout based on visual
        visual_type = visuals[i].lower() if i < len(visuals) else "none"
        
        if visual_type != "none" and visual_type in slide_visuals:
            # Layout: text left, image right
            text_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(4.5), Inches(4))
            image_left = Inches(5.2)
            image_top = Inches(1.5)
            image_width = Inches(4)
            image_height = Inches(4)
        else:
            # Layout: full-width text
            text_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(9), Inches(4.5))

        tf = text_box.text_frame
        tf.word_wrap = True
        tf.margin_bottom = 0
        tf.margin_top = 0
        
        for bullet in bullet_points:
            if bullet.strip():  # Only add non-empty bullets
                p = tf.add_paragraph()
                p.text = "• " + bullet
                p.level = 0
                p.font.size = Pt(20)

        # Add image if specified and file exists
        if visual_type != "none" and visual_type != "none":
            try:
                if os.path.exists(visual_type):
                    slide.shapes.add_picture(visual_type, image_left, image_top, width=image_width, height=image_height)
                else:
                    print(f"Image file not found: {visual_type}")
            except Exception as e:
                print(f"Error adding image {visual_type}: {e}")

    ppt_path = "output/slide_deck.pptx"
    prs.save(ppt_path)
    return ppt_path