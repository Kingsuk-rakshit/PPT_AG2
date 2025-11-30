import os
import json
import requests
import logging
import re
from datetime import datetime
from typing import Annotated, Optional
from dotenv import load_dotenv

from autogen import ConversableAgent, UserProxyAgent, GroupChat, GroupChatManager, LLMConfig


# 1. SETUP & CONFIG
load_dotenv()


logging.basicConfig(level=logging.WARNING)
logger = logging.getLogger("AG2_PPT_Creator")


os.makedirs("ppt_output", exist_ok=True)
os.makedirs("images", exist_ok=True)


PEXELS_API_KEY = os.getenv("PEXELS_API_KEY")


class Colors:
    GREEN = "\033[92m"
    WARNING = "\033[93m"
    FAIL = "\033[91m"
    ENDC = "\033[0m"
    BOLD = "\033[1m"
    BLUE = "\033[94m"


llm_config = {
    "config_list": [{"model": "llama-3.3-70b-versatile", "api_key": os.environ.get("GROQ_API_KEY"), "api_type": "groq"}],
    "temperature": 0.7,
}


# 2. HELPER FUNCTIONS
def clean_json_response(content):
    content = str(content)
    content = content.replace("```json", "").replace("```", "").strip()
    start = content.find("{")
    end = content.rfind("}")
    if start != -1 and end != -1:
        content = content[start:end+1]
    try:
        return json.loads(content)
    except json.JSONDecodeError:
        return None


def fetch_image_from_pexels(query: str) -> Optional[str]:
    if not PEXELS_API_KEY:
        print(f"{Colors.WARNING} PEXELS_API_KEY missing.{Colors.ENDC}")
        return None
    safe_query = "".join(c for c in query if c.isalnum() or c in " -_").strip()
    headers = {"Authorization": PEXELS_API_KEY}
    url = f"https://api.pexels.com/v1/search?query={query}&per_page=1"
    try:
        r = requests.get(url, headers=headers, timeout=10)
        if r.status_code != 200: return None
        data = r.json()
        photos = data.get("photos", [])
        if not photos: return None
        img_url = photos[0]["src"]["medium"]
        img_data = requests.get(img_url, timeout=10).content
        filename = f"images/{safe_query.replace(' ', '_')}_{int(datetime.now().timestamp())}.jpg"
        with open(filename, "wb") as f:
            f.write(img_data)
        print(f"{Colors.GREEN} Fetched image: {filename}{Colors.ENDC}")
        return filename
    except Exception as e:
        logger.error(f"Image fetch error: {e}")
        return None


def enrich_json_with_images(data):
    print(f"{Colors.BLUE} Image_Tool: Processing content for images...{Colors.ENDC}")
    if "slides" in data:
        for slide in data["slides"]:
            query = slide.get("image_search_query", "")
            current_path = slide.get("image_path")
           
            should_fetch = query and (not current_path or not os.path.exists(current_path))


            if should_fetch:
                print(f"{Colors.WARNING} Searching Pexels for: {query}{Colors.ENDC}")
                slide["image_path"] = fetch_image_from_pexels(query)
            elif not query:
                slide["image_path"] = None
            else:
                print(f"{Colors.GREEN} Image already exists: {current_path}{Colors.ENDC}")
               
    return data


# 3. AGENT DEFINITIONS


# A. PLANNER
planner = ConversableAgent(
    name="Planner",
    system_message="""You are a professional PowerPoint content strategist.
   
    MODES:
    1. **CREATION**: Create full JSON structure.
    2. **REFINEMENT**: Update existing JSON based on feedback (e.g., adding slides).


    CONTENT GUIDELINES:
    - **Detailed Content**: Use full sentences.
    - **No Titles in Bullets**: The title field is separate.


    JSON STRUCTURE:
    {
      "presentation_title": "String",
      "slides": [
        {
          "title": "String",
          "content": ["Sentence 1.", "Sentence 2.", "Sentence 3."],
          "image_search_query": "String for Pexels search",
          "image_path": null
        }
      ],
      "conclusion": {
        "title": "Conclusion",
        "content": ["Takeaway 1", "Takeaway 2"]
      }
    }


    IMPORTANT INSTRUCTIONS:
    1. You must always reply with VALID JSON only.
    2. **ALWAYS sets "image_path" to null**. Do not invent file paths.
    3. Never write Python code.
    """,
    llm_config=llm_config,
    human_input_mode="NEVER",
)


# B. IMAGE TOOL
image_tool = UserProxyAgent(
    name="Image_Tool",
    human_input_mode="NEVER",
    code_execution_config=False,
)
def image_tool_reply(recipient, messages, sender, config):
    last_msg = messages[-1]['content']
    data = clean_json_response(last_msg)
    if not data: return True, "Error: Invalid JSON."
    enriched_data = enrich_json_with_images(data)
    return True, json.dumps(enriched_data, indent=2)


image_tool.register_reply([ConversableAgent, GroupChatManager], image_tool_reply, position=0)


# C. CODER
coder = ConversableAgent(
    name="Coder",
    system_message="""You are a Python expert using python-pptx.
    Write a COMPLETE Python script based on the `data` variable.


    CRITICAL INSTRUCTION:
    - Output **ONLY** the Python code block (```python ... ```).
    - **DO NOT** output the JSON data as a separate block. 
    - **SYNTAX CONVERSION**: The input you receive is JSON. When writing the Python variable `data`, you MUST convert JSON syntax to Python syntax:
      - Change `null` -> `None`
      - Change `true` -> `True`
      - Change `false` -> `False`


    *** IMPORTANT ADDITION ***
    - Before adding a picture, check if file exists using:
        if 'image_path' in slide_data and slide_data['image_path'] and os.path.exists(slide_data['image_path']):
            pic = slide.shapes.add_picture(slide_data['image_path'], Inches(7.0), Inches(1.6))


    REQUIREMENTS:
    1. Imports: `json, os, Presentation, Inches, Pt, PP_ALIGN, MSO_AUTO_SIZE` (from pptx.enum.text).
    2. **Embed** the data into a Python dictionary `data = { ... }`. Ensure `None` is used for empty values.
    3. **SETUP**: `prs = Presentation()`.
       - FORCE WIDESCREEN: `prs.slide_width = Inches(13.333)`, `prs.slide_height = Inches(7.5)`.


    4. **SLIDE 1: TITLE SLIDE**
       - Layout 0. Title = `data['presentation_title']`.
       - Center alignment.


    5. **CONTENT SLIDES LOOP** (`data['slides']`):
       - Use Layout 1 (Title + Content).
       
       - **ZONE 1: HEADER (Top 0 to 1.5 inches)**
         - `title_shape = slide.shapes.title`
         - `title_shape.text = slide_data['title']`
         - `title_shape.left = Inches(0.5)`
         - `title_shape.top = Inches(0.3)`
         - `title_shape.width = Inches(12.3)`
         - `title_shape.height = Inches(1.2)`
         - **SAFETY**: `title_shape.text_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE`.


       - **ZONE 2: TEXT BODY (Dynamic Width)**
         - `body = slide.placeholders[1]`
         - `body.top = Inches(1.6)`
         - `body.left = Inches(0.5)`
         - `body.height = Inches(5.3)`
         
         - **CHECK IMAGE**:
           - IF `image_path` is not None and exists:
             - `body.width = Inches(6.0)`  (Half width)
           - ELSE (No Image):
             - `body.width = Inches(12.3)` (Full width)


         - **TEXT SETTINGS**:
           - `body.text_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE`
           - `body.text_frame.word_wrap = True`
           
           - **ADD BULLETS (FORCE 16pt)**:
             - Iterate `content`:
               - `p = body.text_frame.add_paragraph()`
               - `p.text = item`
               - `p.level = 0`
               - `p.font.size = Pt(16)`
               - `p.space_after = Pt(10)`


       - **ZONE 3: IMAGE (Right Column - Only if exists)**
         - IF `image_path` is not None and exists:
           - Add picture: `pic = slide.shapes.add_picture(slide_data['image_path'], Inches(7.0), Inches(1.6))`
           - **RESIZE & CENTER (USE int() FOR CALCULATIONS)**:
             - `max_w = Inches(5.8)`
             - `max_h = Inches(5.3)`
             - `ratio = min(max_w/pic.width, max_h/pic.height)`
             - `pic.width = int(pic.width * ratio)`
             - `pic.height = int(pic.height * ratio)`
             - `center_x = Inches(7.0) + (Inches(5.8) - pic.width) / 2`
             - `pic.left = int(center_x)`
             - `pic.top = Inches(1.6)`


    6. **CONCLUSION SLIDE**:
       - Treat as Content Slide (Full Width).
       - Force Font Size 18.


    7. **THANK YOU SLIDE**:
       - Layout 6 (Blank).
       - Add TextBox: Left=0, Top=2.5, Width=13.333, Height=2.5.
       - Text = "Thank You".
       - **BIG FONT**:
         - `p = tf.paragraphs[0]`
         - `p.alignment = PP_ALIGN.CENTER`
         - `p.font.size = Pt(80)`


    8. **SAVING**:
       - Save to `ppt_output/presentation_[timestamp].pptx`.
       - Print full path.
    """,
    llm_config=llm_config,
    human_input_mode="NEVER",
)



# D. EXECUTOR
executor = UserProxyAgent(
    name="Executor",
    human_input_mode="NEVER",
    code_execution_config={"work_dir": ".", "use_docker": False},
)


# E. ADMIN
admin = UserProxyAgent(
    name="Admin",
    human_input_mode="ALWAYS",
    code_execution_config=False,
    system_message="A human admin."
)


# 4. CUSTOM SPEAKER SELECTION
def custom_speaker_selection(last_speaker, groupchat):
    if last_speaker is admin:
        return planner  
    elif last_speaker is planner:
        return image_tool
    elif last_speaker is image_tool:
        return coder
    elif last_speaker is coder:
        return executor
    elif last_speaker is executor:
        return admin
    else:
        return admin


groupchat = GroupChat(
    agents=[admin, planner, image_tool, coder, executor],
    messages=[],
    max_round=20,
    speaker_selection_method=custom_speaker_selection
)
manager = GroupChatManager(groupchat=groupchat, llm_config=llm_config)


# 5. MAIN EXECUTION
def run_chat():
    print(f"{Colors.BOLD}=== PPT CREATOR ==={Colors.ENDC}")
    initial_topic = input("Enter presentation topic: ")
    if not initial_topic: return
   
    print(f"{Colors.GREEN} Starting Group Chat workflow...{Colors.ENDC}")
    admin.initiate_chat(
        manager,
        message=f"Create a presentation about: {initial_topic}. Ensure 4-5 content slides.",
    )


if __name__ == "__main__":
    run_chat()
