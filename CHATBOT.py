import tkinter as tk
from tkinter import ttk
from docx import Document
from fuzzywuzzy import fuzz
import os
import difflib

# Load knowledge base from Word file 
def load_knowledge_base(doc_path):
    data = {}
    if not os.path.exists(doc_path):
        print("Knowledge base file not found.")
        return data

    doc = Document(doc_path)
    current_section = None

    section_titles = [
        "faculty info", "faculty feedback", "vision", "mission",
        "class timetable", "exam timetable"
    ]

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue

        if text.lower() in section_titles:
            current_section = text.lower()
            data[current_section] = []
        elif current_section:
            data[current_section].append(text)

    return data

# Write conversation log to Word file
def log_conversation(user_query, bot_response, log_path="chatbot_conversations.docx"):
    if os.path.exists(log_path):
        doc = Document(log_path)
    else:
        doc = Document()
        doc.add_heading("Chatbot Conversation Log", level=1)

    doc.add_paragraph(f"User: {user_query}")
    doc.add_paragraph(f"Bot: {bot_response}")
    doc.add_paragraph("-----------------------------")
    doc.save(log_path)

# Load knowledge base
knowledge_base = load_knowledge_base("chatbot_knowledge_base.docx.docx")
print("✅ Loaded:", knowledge_base.keys())



# Get bot response using fuzzy matching
def chatbot_response(user_input):
    user_input = user_input.lower()

    best_match = ""
    best_score = 0
    response = "I'm not sure about that. Try rephrasing or type 'help' to see options."

    for section, items in knowledge_base.items():
        if section in user_input:
            return "\n".join(items)

        for item in items:
            score = difflib.SequenceMatcher(None, user_input, item.lower()).ratio()
            if score > best_score:
                best_score = score
                best_match = item
                response = item

    from fuzzywuzzy import fuzz

def get_best_match_response(user_input, knowledge_base):
    user_input = user_input.lower()
    best_score = 0
    best_match = None

    for key in knowledge_base:
        score = fuzz.partial_ratio(user_input, key.lower())
        if score > best_score:
            best_score = score
            best_match = key

    if best_score > 60:  # You can adjust threshold for sensitivity
        return "\n".join(knowledge_base[best_match])
    elif "help" in user_input:
        return ("Try asking about:\n- Faculty\n- Feedback\n- Vision\n- Mission\n"
                "- Exam timetable\n- Class timetable\n- Events")
    else:
        return "Sorry, I couldn't understand that. Try asking something else or type 'help'."


# GUI Setup
root = tk.Tk()
root.title("Dept. Chatbot - BTech AIDS")
root.geometry("800x800")
root.configure(bg="black")

style = ttk.Style()
style.theme_use("clam")
style.configure("TButton", padding=6, relief="flat", background="gray30", foreground="white", font=("Arial", 10, "bold"))

tk.Label(root, text="🎓 Dept. Chatbot - BTech AIDS", font=("Arial", 16, "bold"), bg="black", fg="white").pack(pady=10)

chat_frame = tk.Frame(root, bg="black")
chat_frame.pack(pady=10)

chat_box = tk.Text(chat_frame, height=25, width=90, bg="black", fg="white", wrap=tk.WORD, bd=2, relief=tk.GROOVE)
chat_box.grid(row=0, column=0)

scrollbar = tk.Scrollbar(chat_frame, command=chat_box.yview)
scrollbar.grid(row=0, column=1, sticky="ns")
chat_box.config(yscrollcommand=scrollbar.set)

chat_box.tag_config("user", foreground="cyan", font=("Arial", 10, "bold"))
chat_box.tag_config("bot", foreground="white", font=("Arial", 10))

input_frame = tk.Frame(root, bg="black")
input_frame.pack(pady=10)

user_input = tk.Entry(input_frame, width=60, font=("Arial", 12), bg="gray20", fg="white", relief=tk.FLAT, insertbackground="white")
user_input.pack(side=tk.LEFT, padx=10)
user_input.focus()

def send_message():
    user_text = user_input.get()
    if user_text.strip():
        chat_box.insert(tk.END, f"You: {user_text}\n", "user")
        response = chatbot_response(user_text)
        chat_box.insert(tk.END, f"Bot: {response}\n\n", "bot")
        chat_box.see(tk.END)
        log_conversation(user_text, response)
        user_input.delete(0, tk.END)

user_input.bind("<Return>", lambda event: send_message())

send_button = ttk.Button(input_frame, text="Send", command=send_message)
send_button.pack(side=tk.LEFT)

suggestion_frame = tk.Frame(root, bg="black")
suggestion_frame.pack(pady=10)

suggestions = ["Faculty", "Feedback", "Class Timetable", "Exam Timetable", "Vision", "Mission", "Events", "Help"]

for sug in suggestions:
    btn = ttk.Button(suggestion_frame, text=sug, width=15,
                     command=lambda q=sug: [user_input.delete(0, tk.END), user_input.insert(0, q), send_message()])
    btn.pack(side=tk.LEFT, padx=4, pady=4)

root.mainloop()
