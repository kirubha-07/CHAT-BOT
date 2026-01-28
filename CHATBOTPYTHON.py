import customtkinter as ctk
from tkinter import filedialog, messagebox
from docx import Document
import os
import difflib
import random
import re
from datetime import datetime

# --- Load knowledge base ---
def load_knowledge_base(doc_path):
    data = {}
    if not os.path.exists(doc_path):
        print("Knowledge base file not found.")
        return data

    doc = Document(doc_path)
    current_section = None

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue

        if para.style.name.startswith("Heading") or any(text.lower().startswith(k) for k in ["faculty", "exam", "vision", "mission", "feedback", "timetable"]):
            current_section = text.lower()
            data[current_section] = []
        elif current_section:
            data[current_section].append(text)

    return data

# --- Log chat to Word file ---
def log_conversation(user_query, bot_response, log_path="chatbot_conversations.docx"):
    if os.path.exists(log_path):
        doc = Document(log_path)
    else:
        doc = Document()
        doc.add_heading("Chatbot Conversation Log", level=1)

    doc.add_paragraph(f"{datetime.now().strftime('%Y-%m-%d %H:%M')} | User: {user_query}")
    doc.add_paragraph(f"Bot: {bot_response}")
    doc.add_paragraph("-----------------------------")
    doc.save(log_path)

def chatbot_response(user_input):
    user_input_original = user_input.strip()
    user_input = user_input.lower().strip()

    if not knowledge_base:
        return "⚠️ Please load a knowledge base file using the 📂 button first."

    # Soft keyword aliasing
    keyword_aliases = {
        "python": "python programming",
        "ds": "data structures",
        "iot": "internet of things",
        "ai": "artificial intelligence",
        "hod": "head of department",
        "vision": "vision",
        "mission": "mission",
        "feedback": "feedback",
        "exam": "exam timetable",
        "test": "exam timetable",
        "schedule": "timetable",
        "faculty": "faculty",
        "teacher": "faculty",
        "sir": "faculty",
        "ma'am": "faculty",
        "madam": "faculty",
        "placement": "placements",
        "job": "placements",
        "club": "clubs",
        "event": "events",
        "subject": "faculty"
    }

    for key, val in keyword_aliases.items():
        if key in user_input:
            user_input = user_input.replace(key, val)

    # Handle Feedback specifically
    if "feedback" in user_input:
        matching_lines = []
        for entry in knowledge_base.get("feedback", []):
            if any(word in entry.lower() for word in ["submit", "portal", "mandatory", "feedback", "student"]):
                matching_lines.append(entry)
        if matching_lines:
            return f"📝 Feedback Info:\n\n" + "\n".join(f"- {line}" for line in matching_lines)
        else:
            return "⚠️ I couldn't find feedback-related details in the file."

    # Help handler
    elif "help" in user_input or "what can you do" in user_input:
        return (
            "🤖 You can ask me things like:\n"
            "- Who teaches Python?\n"
            "- What's the Vision or Mission?\n"
            "- When is the IoT exam?\n"
            "- Show placement or club details\n"
            "- Feedback submission process\n"
            "- Class timetable for Tuesday"
        )

    # General matching using fuzzy logic
    best_score = 0
    best_section = ""
    best_entry = ""

    for section, entries in knowledge_base.items():
        for entry in entries:
            entry_lower = entry.lower()
            score = difflib.SequenceMatcher(None, user_input, entry_lower).ratio()

            for keyword in keyword_aliases.keys():
                if keyword in user_input and keyword_aliases[keyword] in entry_lower:
                    score += 0.2  # Boost score if alias found

            if score > best_score:
                best_score = score
                best_entry = entry
                best_section = section

        section_score = difflib.SequenceMatcher(None, user_input, section.lower()).ratio()
        if section_score > best_score:
            best_score = section_score
            best_section = section
            best_entry = "\n".join(knowledge_base[section])

    if best_score > 0.45:
        ai_intro = random.choice([
            "Here’s what I found for you:",
            "Sure, here's the information:",
            "Absolutely, here's what I know:",
            "Let me help with that:",
            "I’ve got the details you need:"
        ])
        return f"🤖 {ai_intro}\n\n📂 *Section:* {best_section.title()}\n📎 *Details:* {best_entry}"

    # 🔽 Fallback if no strong match found
    return "🤔 I couldn’t find an exact match, but feel free to rephrase or check the Help suggestions."

    # First: Match entire section by name
    for section, content_list in knowledge_base.items():
        score = difflib.SequenceMatcher(None, user_input, section).ratio()
        if score > best_score:
            best_score = score
            best_section = section
            best_entry = "\n".join(content_list)

    # Second: Match individual lines inside all sections
    for section, content_list in knowledge_base.items():
        for entry in content_list:
            score = difflib.SequenceMatcher(None, user_input, entry.lower()).ratio()
            if score > best_score:
                best_score = score
                best_section = section
                best_entry = entry

    # Final scoring decision
    if best_score > 0.55:
        ai_prefixes = [
            "Here’s what I found for you:",
            "This might help:",
            "Absolutely! Here's the info:",
            "Sure! Here's what I got:",
            "Glad you asked! Take a look:"
        ]
        return f"🤖 {random.choice(ai_prefixes)}\n\n{best_entry}"
    
    elif "help" in user_input or "what can you do" in user_input:
        return ("🧠 You can ask me about things like:\n"
                "- Faculty Info\n- Feedback\n- Vision & Mission\n"
                "- Class or Exam Timetables\n- Events & More")
    
    else:
        return ("🤔 I couldn’t quite figure that out. "
                "Try using simpler words or click 'Help' for ideas.")


# --- GUI Setup ---
ctk.set_appearance_mode("dark")
ctk.set_default_color_theme("blue")
app = ctk.CTk()
app.title("🤖 Department Chatbot – BTech AIDS")
app.geometry("880x820")

title_label = ctk.CTkLabel(app, text="🤖 Department Chatbot – BTech AIDS", font=("Arial", 22, "bold"))
title_label.pack(pady=15)

chat_frame = ctk.CTkFrame(app)
chat_frame.pack(pady=10, padx=10, fill="both", expand=True)

chat_box = ctk.CTkTextbox(chat_frame, width=850, height=500, font=("Arial", 13), wrap="word", activate_scrollbars=True)
chat_box.pack(padx=10, pady=10, fill="both", expand=True)

input_frame = ctk.CTkFrame(app, fg_color="transparent")
input_frame.pack(pady=10)

user_input = ctk.CTkEntry(input_frame, width=600, font=("Arial", 14))
user_input.pack(side="left", padx=10)
user_input.focus()

def send_message():
    query = user_input.get().strip()
    if query:
        chat_box.insert("end", f"You: {query}\n", "user")
        response = chatbot_response(query)
        chat_box.insert("end", f"Bot: {response}\n\n")
        chat_box.see("end")
        log_conversation(query, response)
        user_input.delete(0, "end")

user_input.bind("<Return>", lambda e: send_message())
send_button = ctk.CTkButton(input_frame, text="Send", command=send_message)
send_button.pack(side="left")

# Suggestion Buttons
suggestions = ["Faculty", "Feedback", "Class Timetable", "Exam Timetable", "Vision", "Mission", "Help"]
btn_frame = ctk.CTkFrame(app, fg_color="transparent")
btn_frame.pack(pady=5)

for text in suggestions:
    ctk.CTkButton(btn_frame, text=text, width=120, command=lambda t=text: [user_input.delete(0, "end"), user_input.insert(0, t), send_message()]).pack(side="left", padx=6)

# Load Word File
def import_knowledge_file():
    global knowledge_base
    filepath = filedialog.askopenfilename(filetypes=[("Word files", "*.docx")])
    if filepath:
        knowledge_base = load_knowledge_base(filepath)
        chat_box.insert("end", f"✅ Knowledge base loaded: {os.path.basename(filepath)}\n\n")
        messagebox.showinfo("Success", "Knowledge base loaded successfully!")

ctk.CTkButton(app, text="📂 Import Knowledge File", command=import_knowledge_file).pack(pady=10)

# Load empty initially
knowledge_base = {}

app.mainloop()
