import os
import json
import requests
import logging
import re
from datetime import datetime
from typing import Annotated, Optional
from dotenv import load_dotenv


from autogen import ConversableAgent, UserProxyAgent, LLMConfig

# 1. SETUP & CONFIG
load_dotenv()


logging.basicConfig(level=logging.INFO)
logger = logging.getLogger("AG2_PPT_Creator")


# Setup Directories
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


# 2. CONFIGURATION FOR LLM
llm_config = {
    "config_list": [{"model": "llama-3.3-70b-versatile", "api_key": os.environ.get("GROQ_API_KEY"), "api_type": "groq"}],
    "temperature": 0.7,
}


# 3. HELPER: IMAGE FETCHER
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
        print(f"  Fetched image: {filename}")
        return filename
    except Exception as e:
        logger.error(f"Image fetch error: {e}")
        return None


# 4. AGENTS

#  PLANNER 
planner_system_message = """
You are a professional PowerPoint content strategist.


MODES:
1. **CREATION**: If asked for a new topic, create a full JSON structure.
2. **REFINEMENT**: If provided with "Current JSON" and "User Feedback", UPDATE the JSON to meet the feedback. Keep the rest of the content intact unless asked to change it.


STRUCTURE:
Return a single JSON object with:
- "presentation_title": string
- "subtitle": string
- "table_of_contents": array of strings
- "slides": array of objects:
    - "title": string
    - "content": array of strings (bullet points)
    - "image_search_query": string
- "conclusion": object with "title" and "content"


IMPORTANT:
- No markdown formatting (no ```json).
- No asterisks/dashes in bullet text.
- Return ONLY valid JSON.
"""


planner = ConversableAgent(
    name="planner",
    system_message=planner_system_message,
    llm_config=llm_config,
    human_input_mode="NEVER",
)


#  CODER 
coder_system_message = """
You are a Python expert using python-pptx.


Write a COMPLETE Python script to generate the PPTX based on the `data` variable.


REQUIREMENTS:
1. Imports: `json`, `os`, `Presentation`, `Inches`, `Pt`, `PP_ALIGN` from `pptx`, `MSO_AUTO_SIZE` from `pptx.enum.text`.
2. Define `data` variable.
3. Setup `prs` (Widescreen 16:9).
4. Loop `data['slides']`:
   - Layout 1 (`prs.slide_layouts[1]`).
   - Insert Title (`slide.shapes.title.text = ...`).
   
   - **Text Placeholder (placeholders[1]):**
     - `body = slide.placeholders[1]`
     - Move to Left=0.5, Top=1.5, Width=6.0, Height=5.0.
     - Set `body.text_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE`.
     - Add bullets.


   - **Image (Right Side):**
     - If `image_path` exists:
       - **USE: `pic = slide.shapes.add_picture(path, left, top, height=...)`**
       - Left=7.0, Top=1.5, Height=4.5.
       - Check overflow: `if (pic.left + pic.width) > prs.slide_width: pic.width = ...`


5. **SAVING:**
   - Use `output_dir = os.path.join(os.getcwd(), "ppt_output")`
   - Use `os.makedirs(output_dir, exist_ok=True)`
   - Save to `os.path.join(output_dir, f"presentation_{timestamp}.pptx")`
   - Print the final absolute path.


OUTPUT:
- Return ONLY the Python code block wrapped in ```python ... ```.
"""


coder = ConversableAgent(
    name="coder",
    system_message=coder_system_message,
    llm_config=llm_config,
    human_input_mode="NEVER",
)


executor = UserProxyAgent(
    name="executor",
    system_message="Executor",
    human_input_mode="NEVER",
    code_execution_config={"work_dir": ".", "use_docker": False},
)



# 5. LOGIC FLOW
def clean_json_response(content):
    """Helper to clean markdown from JSON"""
    content = content.replace("```json", "").replace("```", "").strip()
    try:
        return json.loads(content)
    except:
        match = re.search(r"\{[\s\S]*\}", content)
        return json.loads(match.group(0)) if match else None


def get_planner_content(topic):
    prompt = f"Create a presentation about: {topic}. Ensure 4-5 content slides."
    print(f"{Colors.GREEN} Planner generating content...{Colors.ENDC}")
    chat = executor.initiate_chat(planner, message=prompt, max_turns=1)
    return clean_json_response(chat.chat_history[-1]['content'])


def refine_planner_content(current_data, feedback):
    data_str = json.dumps(current_data, indent=2)
    prompt = (
        f"CURRENT JSON:\n{data_str}\n\n"
        f"USER FEEDBACK: {feedback}\n\n"
        "TASK: Update the JSON based on the feedback. Return the full valid JSON."
    )
    print(f"{Colors.BLUE} Planner refining content...{Colors.ENDC}")
    chat = executor.initiate_chat(planner, message=prompt, max_turns=1)
    return clean_json_response(chat.chat_history[-1]['content'])


def enrich_with_images(data):
    print(f"{Colors.GREEN} Checking/Fetching images...{Colors.ENDC}")
    if "slides" in data:
        for slide in data["slides"]:
            query = slide.get("image_search_query", "")
            if query and not slide.get("image_path"):
                slide["image_path"] = fetch_image_from_pexels(query)
            elif not query:
                slide["image_path"] = None
    return data


def generate_ppt_code(data):
    print(f"{Colors.GREEN} Coder writing Python script...{Colors.ENDC}")
    data_str = json.dumps(data, indent=2)
    prompt = f"Here is the data. Write the script:\n\n{data_str}"
   
    chat = executor.initiate_chat(coder, message=prompt, max_turns=1)
    last_msg = chat.chat_history[-1]['content']
    code_block = last_msg.replace("```python", "").replace("```", "").strip()
   
    print(f"{Colors.GREEN} Executing script...{Colors.ENDC}")
    success = False
    try:
        exec_globals = {}
        exec(code_block, exec_globals)
        print(f"{Colors.GREEN} Execution successful!{Colors.ENDC}")
        success = True
    except Exception as e:
        print(f"{Colors.FAIL} Execution Error:\n{e}{Colors.ENDC}")
        # Print snippet of code where error might be to help debug
        print(f"{Colors.WARNING}Code snippet that failed (last 500 chars):\n...{code_block[-500:]}{Colors.ENDC}")
   
    return success



# 6. MAIN APP
def run_app():
    print(f"{Colors.BOLD}=== AGENTIC PPT CREATOR ==={Colors.ENDC}")
   
    topic = input("Enter presentation topic: ").strip()
    if not topic: return


    ppt_data = get_planner_content(topic)
    if not ppt_data: return


    while True:
        ppt_data = enrich_with_images(ppt_data)
       
        # Returns True if success, False if error
        if generate_ppt_code(ppt_data):
            print(f"\n{Colors.BOLD}--- Review Step ---{Colors.ENDC}")
            print("The PPT has been generated in 'ppt_output'.")
           
            feedback = input(f"{Colors.BLUE}Enter feedback to refine (or press Enter to exit): {Colors.ENDC}").strip()
            if not feedback:
                print("Exiting. Enjoy your presentation!")
                break
           
            # Refine
            new_data = refine_planner_content(ppt_data, feedback)
            if new_data:
                ppt_data = new_data
            else:
                print(f"{Colors.FAIL}Failed to refine data.{Colors.ENDC}")
        else:
            print(f"{Colors.FAIL}PPT Generation failed. Please try again or restart.{Colors.ENDC}")
            break


if __name__ == "__main__":
    run_app()
