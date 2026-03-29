import os
import google.generativeai as genai
from dotenv import load_dotenv

# Load environment variables
load_dotenv()

# Configure Gemini API
API_KEY = os.getenv("GEMINI_API_KEY")
if API_KEY:
    genai.configure(api_key=API_KEY)

def generate_section_summary(section_name: str, content: str) -> str:
    """Uses Gemini to generate a concise summary for a given paper section."""
    if not API_KEY:
        print("Warning: GEMINI_API_KEY not found. Skipping summarization.")
        return ""
    
    if not content or len(content.strip()) < 50:
        # Don't summarize very short sections
        return ""

    try:
        model = genai.GenerativeModel('gemini-2.5-flash')
        prompt = (
            f"You are an academic assistant. Please provide a concise, structured summary "
            f"(1-2 short paragraphs or a few bullet points) of the following "
            f"'{section_name}' section from a research paper.\n\n"
            f"Original Content:\n{content}\n\n"
            f"Summary:"
        )
        response = model.generate_content(prompt)
        return response.text.strip()
    except Exception as e:
        print(f"Error generating summary for {section_name}: {e}")
        return ""

def preprocess_paper_data(data: dict) -> dict:
    """
    Iterates through paper sections and generates AI summaries for them.
    Adds them as new keys (e.g., 'introduction_summary') in the data dict.
    """
    # Keys we want to summarize
    sections_to_summarize = [
        "introduction", 
        "related_work", 
        "methodology", 
        "implementation", 
        "results", 
        "conclusion"
    ]

    for section in sections_to_summarize:
        content = data.get(section)
        if content and isinstance(content, str) and content.strip():
            summary = generate_section_summary(section, content)
            if summary:
                data[f"{section}_summary"] = summary

    return data
