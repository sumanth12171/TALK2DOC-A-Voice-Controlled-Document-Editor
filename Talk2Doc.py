import customtkinter as ctk
import tkinter
from tkinter import filedialog, messagebox
import threading
import queue
import time
import re
import os

# --- Core Dependencies ---
import speech_recognition as sr
import pyttsx3
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
import pyparsing as pp
from PIL import Image, ImageTk
import matplotlib
matplotlib.use("TkAgg")
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
from fpdf import FPDF # PDF library

# ==============================================================================
# --- Interactive Help Window Class ---
# ==============================================================================
class HelpWindow(ctk.CTkToplevel):
    def __init__(self, master):
        super().__init__(master)
        self.title("Talk2Doc Help")
        self.geometry("700x500")
        self.transient(master)

        self.help_content = {
            "Getting Started": """
Welcome to Talk2Doc!

This application allows you to create and format documents entirely with your voice.

HOW TO USE:
1. Click '🎤 Start Listening' to activate the microphone.

2. Begin speaking to dictate text directly into the editor.

3. Use the voice commands to format, create objects, or manage the application.

4. Click '⏹️ Stop Listening' when you're finished.

5. Use the Export buttons to save your work.
""",
            "Formatting": """
**Writing & Formatting Commands**

• `write [your text here]`
• `write in bold [your text]`
• `write in italic [your text]`
• `write heading [your text]`
• `new paragraph` or `next line`
""",
            "Alignment & Font": """
**Alignment & Font Commands**

• `align text left` / `center` / `right` / `justify`
• `set font size to [number]` (e.g., 16)
• `set font to [font name]` (e.g., Times New Roman)
""",
            "Tables & Lists": """
**Tables & Lists Commands**

• `add bullet point [your text]`
• `create table [rows] by [columns]` (e.g., create table 3 by 4)
• `in table write 'text' in row [num] column [num]`
""",
            "Charts": """
**Chart Commands**

• `create bar chart [label] [value] and [label] [value]`
• `create pie chart [label] [value] and [label] [value]`
• `create line chart [label] [value] and [label] [value]`
""",
            "App Control": """
**Application Control Commands**

• `export document` (Saves as Word)
• `export pdf` (Saves as PDF)
• `clear document`
• `read document`
• `stop listening`
• `exit application`
"""
        }
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        sidebar = ctk.CTkFrame(self, width=150, corner_radius=0)
        sidebar.grid(row=0, column=0, sticky="nsw")
        self.content_textbox = ctk.CTkTextbox(self, wrap="word", font=("Segoe UI", 14))
        self.content_textbox.grid(row=0, column=1, sticky="nsew", padx=15, pady=15)
        for category in self.help_content.keys():
            button = ctk.CTkButton(sidebar, text=category, command=lambda cat=category: self.show_content(cat), anchor="w")
            button.pack(fill="x", padx=10, pady=5)
        self.show_content("Getting Started")

    def show_content(self, category):
        content = self.help_content.get(category, "Content not found.")
        self.content_textbox.configure(state="normal")
        self.content_textbox.delete("1.0", "end")
        self.content_textbox.insert("1.0", content)
        self.content_textbox.configure(state="disabled")

# --- Main Application Class ---
class Talk2DocApp(ctk.CTk):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.title("Talk2Doc - Modern Voice Editor")
        self.geometry("1200x800")
        self.minsize(800, 600)
        self.colors = {
            "dark_bg": "#2B2D42", "editor_bg_dark": "#EDF2F4", "editor_bg_light": "#FFFFFF",
            "primary_btn": "#219EBC", "secondary_btn": "#8D99AE", "hover_color": "#4A4E69",
            "light_text": "#FFFFFF", "dark_text": "#1A1A1A"
        }
        self.command_queue, self.tts_queue, self.tts_lock = queue.Queue(), queue.Queue(), threading.Lock()
        self.listening, self.recognizer, self.tts_engine = False, sr.Recognizer(), pyttsx3.init()
        self.doc = Document()
        self.doc.add_heading("Talk2Doc Document", level=1)
        self.current_paragraph = self.doc.add_paragraph()
        self.active_tables = []
        self.is_closing, self.current_font_family, self.current_font_size, self.current_alignment = False, "Segoe UI", 16, WD_ALIGN_PARAGRAPH.LEFT
        self.help_window = None
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self._create_widgets()
        self._initialize_parser()
        self.after(100, self.process_queue)
        self.protocol("WM_DELETE_WINDOW", self.on_closing)
        ctk.set_appearance_mode("dark")

    def _create_widgets(self):
        self.sidebar_frame = ctk.CTkFrame(self, width=200, fg_color=self.colors["dark_bg"], corner_radius=0)
        self.sidebar_frame.grid(row=0, column=0, rowspan=2, sticky="nsw")
        self.sidebar_frame.grid_propagate(False)
        self.listen_button = ctk.CTkButton(self.sidebar_frame, text="🎤 Start Listening", font=ctk.CTkFont(size=14, weight="bold"), fg_color=self.colors["primary_btn"], hover_color="#1A7E96", text_color=self.colors["light_text"], height=40, anchor="w", command=self.toggle_listening)
        self.listen_button.pack(fill="x", padx=20, pady=(30, 10))
        self.export_word_button = ctk.CTkButton(self.sidebar_frame, text="📄 Export to Word", fg_color=self.colors["secondary_btn"], hover_color=self.colors["hover_color"], height=35, anchor="w", command=self.export_to_word)
        self.export_word_button.pack(fill="x", padx=20, pady=10)
        self.export_pdf_button = ctk.CTkButton(self.sidebar_frame, text="📄 Export to PDF", fg_color=self.colors["secondary_btn"], hover_color=self.colors["hover_color"], height=35, anchor="w", command=self.export_to_pdf)
        self.export_pdf_button.pack(fill="x", padx=20, pady=10)
        self.clear_button = ctk.CTkButton(self.sidebar_frame, text="🗑️ Clear Document", fg_color=self.colors["secondary_btn"], hover_color=self.colors["hover_color"], height=35, anchor="w", command=self.clear_document)
        self.clear_button.pack(fill="x", padx=20, pady=10)
        self.help_button = ctk.CTkButton(self.sidebar_frame, text="❓ Help", fg_color=self.colors["secondary_btn"], hover_color=self.colors["hover_color"], height=35, anchor="w", command=self.open_help_window)
        self.help_button.pack(fill="x", padx=20, pady=10)
        theme_label = ctk.CTkLabel(self.sidebar_frame, text="Dark Mode", text_color=self.colors["light_text"])
        theme_label.pack(side="bottom", padx=20, pady=(0, 5))
        self.theme_switch = ctk.CTkSwitch(self.sidebar_frame, text="", width=0, command=self.toggle_theme)
        self.theme_switch.pack(side="bottom", padx=20, pady=(0, 20))
        self.theme_switch.select()
        self.main_area = ctk.CTkFrame(self, fg_color=self.colors["editor_bg_dark"], corner_radius=0)
        self.main_area.grid(row=0, column=1, sticky="nsew")
        self.main_area.grid_rowconfigure(1, weight=1)
        self.main_area.grid_columnconfigure(0, weight=1)
        title_frame = ctk.CTkFrame(self.main_area, fg_color="transparent")
        title_frame.grid(row=0, column=0, sticky="ew", pady=(5,0))
        self.app_title = ctk.CTkLabel(title_frame, text="Talk2Doc", font=ctk.CTkFont(size=24, weight="bold"), text_color=self.colors["primary_btn"])
        self.app_title.pack(pady=10)
        self.textbox = tkinter.Text(self.main_area, font=(self.current_font_family, self.current_font_size), wrap="word", bg=self.colors["editor_bg_dark"], fg=self.colors["dark_text"], insertbackground=self.colors["dark_text"], relief="flat", borderwidth=0, padx=10, pady=10, undo=True)
        self.textbox.grid(row=1, column=0, sticky="nsew", padx=10, pady=(0, 10))
        self.textbox.bind("<KeyRelease>", self.update_word_count)
        find_frame = ctk.CTkFrame(self.main_area, fg_color=self.colors["dark_bg"])
        find_frame.grid(row=2, column=0, sticky="ew", padx=10, pady=10)
        self.find_entry = ctk.CTkEntry(find_frame, placeholder_text="Find...")
        self.find_entry.pack(side="left", padx=10, pady=10, fill="x", expand=True)
        self.find_button = ctk.CTkButton(find_frame, text="Find", width=80, fg_color=self.colors["secondary_btn"], command=self.find_text)
        self.find_button.pack(side="left", padx=(0, 10), pady=10)
        self.replace_entry = ctk.CTkEntry(find_frame, placeholder_text="Replace with...")
        self.replace_entry.pack(side="left", padx=10, pady=10, fill="x", expand=True)
        self.replace_button = ctk.CTkButton(find_frame, text="Replace", width=80, fg_color=self.colors["secondary_btn"], command=self.find_and_replace)
        self.replace_button.pack(side="left", padx=(0, 10), pady=10)
        self.status_bar = ctk.CTkFrame(self, height=30, fg_color=self.colors["dark_bg"], corner_radius=0)
        self.status_bar.grid(row=1, column=1, sticky="sew")
        self.status_bar.grid_propagate(False)
        self.status_label = ctk.CTkLabel(self.status_bar, text="Status: Idle", text_color=self.colors["light_text"])
        self.status_label.pack(side="left", padx=15)
        self.word_count_label = ctk.CTkLabel(self.status_bar, text="Words: 0", text_color=self.colors["light_text"])
        self.word_count_label.pack(side="right", padx=15)

    def toggle_theme(self):
        is_dark = self.theme_switch.get() == 1
        new_mode = "dark" if is_dark else "light"
        editor_bg = self.colors["editor_bg_dark"] if is_dark else self.colors["editor_bg_light"]
        ctk.set_appearance_mode(new_mode)
        self.main_area.configure(fg_color=editor_bg)
        self.textbox.configure(bg=editor_bg, fg=self.colors["dark_text"], insertbackground=self.colors["dark_text"])

    def open_help_window(self):
        if self.help_window is None or not self.help_window.winfo_exists():
            self.help_window = HelpWindow(self)
        else:
            self.help_window.focus()
            
    def export_to_word(self):
        file_path = filedialog.asksaveasfilename(defaultextension=".docx", filetypes=[("Word Document", "*.docx")])
        if file_path:
            try:
                self.doc.save(file_path)
                self.speak("Document exported successfully.")
                messagebox.showinfo("Success", f"Document saved to {file_path}")
            except Exception as e:
                self.speak("Failed to export document.")
                messagebox.showerror("Error", f"Could not save document: {e}")

    def export_to_pdf(self):
        file_path = filedialog.asksaveasfilename(defaultextension=".pdf", filetypes=[("PDF Document", "*.pdf")])
        if not file_path:
            return
        try:
            content = self.textbox.get("1.0", "end-1c")
            pdf = FPDF()
            pdf.add_page()
            pdf.add_font("DejaVu", "", "DejaVuSans.ttf", uni=True)
            pdf.set_font("DejaVu", size=12)
            pdf.multi_cell(0, 5, text=content)
            pdf.output(file_path)
            self.speak("PDF exported successfully.")
            messagebox.showinfo("Success", f"PDF saved to {file_path}")
        except RuntimeError:
             messagebox.showwarning("Font Error", "DejaVu font not found. Please download 'DejaVuSans.ttf' and place it in the same folder as the script.")
        except Exception as e:
            self.speak("Failed to export PDF.")
            messagebox.showerror("Error", f"Could not save PDF: {e}")
            
    def _initialize_parser(self):
        number = pp.Word(pp.nums).set_parse_action(lambda t: int(t[0]))
        text_content = pp.restOfLine.set_parse_action(lambda t: t[0].strip())
        write_action = pp.CaselessKeyword("write") | pp.CaselessKeyword("right")
        style_combo = (pp.Optional(pp.CaselessKeyword("bold")("bold")) & pp.Optional(pp.CaselessKeyword("italic")("italic")) & pp.Optional(pp.CaselessKeyword("underline")("underline")))
        write_cmd = (write_action + pp.Optional(pp.oneOf("in and")) + pp.Optional(style_combo) + pp.Optional(pp.CaselessKeyword("heading")("heading")) + text_content("content")).set_parse_action(self.handle_write)
        apply_format_cmd = (pp.CaselessKeyword("apply") + pp.oneOf("bold italic underline")("style")).set_parse_action(self.handle_apply_format_to_selection)
        align_cmd = (pp.CaselessKeyword("align") + pp.Optional(pp.CaselessKeyword("text")) + pp.Optional(pp.CaselessKeyword("to")) + pp.oneOf("left center centre right justify", caseless=True)("direction")).set_parse_action(self.handle_alignment)
        set_font_size_cmd = (pp.CaselessKeyword("set font size") + pp.Optional(pp.CaselessKeyword("to")) + number("size")).set_parse_action(self.handle_font_size)
        set_font_cmd = (pp.CaselessKeyword("set font") + pp.Optional(pp.CaselessKeyword("to")) + text_content("font_name")).set_parse_action(self.handle_font_family)
        next_line_cmd = (pp.CaselessKeyword("new paragraph") | pp.CaselessKeyword("next line")).set_parse_action(self.handle_next_line)
        bullet_cmd = (pp.CaselessKeyword("add bullet point") + text_content("content")).set_parse_action(self.handle_bullet_point)
        create_table_cmd = (pp.CaselessKeyword("create table") + number("rows") + pp.CaselessKeyword("by") + number("cols")).set_parse_action(self.handle_create_table)
        write_table_cmd = (pp.CaselessKeyword("in table write") + pp.QuotedString("'")("content") + pp.CaselessKeyword("in row") + number("row") + pp.CaselessKeyword("column") + number("col")).set_parse_action(self.handle_write_to_table)
        chart_data_pair = pp.Group(pp.Word(pp.alphas)("label") + number("value"))
        create_chart_cmd = (pp.CaselessKeyword("create") + pp.oneOf("bar pie line")("chart_type") + pp.CaselessKeyword("chart") + pp.delimitedList(chart_data_pair, delim=pp.CaselessLiteral("and"))("data")).set_parse_action(self.handle_create_chart)
        export_word_cmd = pp.CaselessKeyword("export document").set_parse_action(lambda: self.export_to_word())
        export_pdf_cmd = pp.CaselessKeyword("export pdf").set_parse_action(lambda: self.export_to_pdf())
        clear_cmd = pp.CaselessKeyword("clear document").set_parse_action(lambda: self.clear_document())
        read_cmd = pp.CaselessKeyword("read document").set_parse_action(self.handle_read_document)
        stop_cmd = pp.CaselessKeyword("stop listening").set_parse_action(lambda: self.toggle_listening())
        exit_cmd = pp.CaselessKeyword("exit application").set_parse_action(lambda: self.on_closing())
        self.command_parser = pp.Or([next_line_cmd, apply_format_cmd, align_cmd, set_font_size_cmd, set_font_cmd, bullet_cmd, write_table_cmd, create_table_cmd, create_chart_cmd, export_word_cmd, export_pdf_cmd, clear_cmd, read_cmd, stop_cmd, exit_cmd, write_cmd])

    def process_queue(self):
        try:
            message_type, payload = self.command_queue.get(block=False)
            if message_type == "status_update": self.update_status(payload)
            elif message_type == "command_recognized": self.process_command(payload)
            elif message_type == "recognition_error": self.update_status(f"Error: {payload}"); self.speak(f"Sorry, I encountered an error: {payload}")
            elif message_type == "unknown_value": self.update_status("Could not understand audio.")
        except queue.Empty: pass
        if not self.is_closing: self.after(100, self.process_queue)

    def listen_loop(self):
        self.command_queue.put(("status_update", "Calibrating..."))
        with sr.Microphone() as source:
            self.recognizer.adjust_for_ambient_noise(source, duration=1)
            while self.listening:
                self.command_queue.put(("status_update", "Listening..."))
                try:
                    audio = self.recognizer.listen(source)
                    self.command_queue.put(("status_update", "Recognizing..."))
                    command = self.recognizer.recognize_google(audio).lower().strip()
                    if command: self.command_queue.put(("command_recognized", command))
                except sr.UnknownValueError: self.command_queue.put(("unknown_value", None))
                except sr.RequestError as e: self.command_queue.put(("recognition_error", str(e)))
                except Exception as e: self.command_queue.put(("recognition_error", f"Unexpected error: {e}"))

    def speak_in_thread(self, text):
        with self.tts_lock:
            try:
                self.tts_engine.say(text)
                self.tts_engine.runAndWait()
            except Exception as e: print(f"TTS Error: {e}")

    def toggle_listening(self):
        if not self.listening:
            self.listening = True
            self.listen_button.configure(text="⏹️ Stop Listening")
            self.update_status("Starting listener...")
            self.listen_thread = threading.Thread(target=self.listen_loop, daemon=True)
            self.listen_thread.start()
        else:
            self.listening = False
            self.listen_button.configure(text="🎤 Start Listening")
            self.update_status("Stopped listening.")
            self.speak("Stopped listening.")

    def speak(self, text):
        while not self.tts_queue.empty():
            try: self.tts_queue.get_nowait()
            except queue.Empty: continue
        tts_thread = threading.Thread(target=self.speak_in_thread, args=(text,), daemon=True)
        tts_thread.start()

    def update_status(self, message): self.status_label.configure(text=f"Status: {message}")
    def update_word_count(self, event=None):
        content = self.textbox.get("1.0", "end-1c")
        word_count = len(content.split()) if content.strip() else 0
        self.word_count_label.configure(text=f"Words: {word_count}")

    def clear_document(self):
        if messagebox.askokcancel("Clear Document", "Are you sure? This cannot be undone."):
            self.textbox.delete("1.0", "end")
            self.doc = Document(); self.doc.add_heading("Talk2Doc Document", level=1)
            self.current_paragraph = self.doc.add_paragraph()
            self.active_tables.clear()
            self.update_word_count(); self.speak("Document cleared.")

    def on_closing(self): self.is_closing = True; self.listening = False; self.destroy()
    def find_text(self):
        search_term = self.find_entry.get()
        if not search_term: return
        self.textbox.tag_remove('found', '1.0', 'end')
        start_pos = '1.0'
        while True:
            start_pos = self.textbox.search(search_term, start_pos, stopindex='end', nocase=1)
            if not start_pos: break
            end_pos = f"{start_pos}+{len(search_term)}c"
            self.textbox.tag_add('found', start_pos, end_pos); start_pos = end_pos
        self.textbox.tag_config('found', foreground='white', background='blue')

    def find_and_replace(self):
        search_term = self.find_entry.get()
        replace_term = self.replace_entry.get()
        if not search_term or replace_term is None: return
        start_pos = '1.0'; count = 0
        while True:
            start_pos = self.textbox.search(search_term, start_pos, stopindex='end', nocase=1, count=tkinter.IntVar())
            if not start_pos: break
            end_pos = f"{start_pos}+{len(search_term)}c"
            self.textbox.delete(start_pos, end_pos)
            self.textbox.insert(start_pos, replace_term)
            start_pos = f"{start_pos}+{len(replace_term)}c"; count += 1
        if count > 0: self.speak(f"Replaced {count} instances.")
        else: self.speak("Term not found.")
        
    def process_command(self, command_text):
        try:
            self.update_status(f"Processing: '{command_text}'")
            self.command_parser.parse_string(command_text, parse_all=True)
        except pp.ParseException:
            self.handle_write(pp.ParseResults.from_dict({'content': command_text}))
            self.update_status(f"Wrote: '{command_text[:30]}...'")

    def handle_write(self, result):
        content = result.get("content", "").strip()
        if not content: return
        is_heading, is_bold, is_italic, is_underline = "heading" in result, "bold" in result, "italic" in result, "underline" in result
        tags = [tag for tag, present in [('h1', is_heading), ('bold', is_bold), ('italic', is_italic), ('underline', is_underline)] if present]
        alignment_map = {WD_ALIGN_PARAGRAPH.LEFT: 'left', WD_ALIGN_PARAGRAPH.CENTER: 'center', WD_ALIGN_PARAGRAPH.RIGHT: 'right', WD_ALIGN_PARAGRAPH.JUSTIFY: 'left'}
        tags.append(alignment_map.get(self.current_alignment, 'left'))
        prefix = ""
        if self.textbox.index("end-1c") != "1.0" and self.textbox.get("end-2c") not in ("\n", " "): prefix = " "
        self.textbox.insert("end", f"\n{content}\n" if is_heading else prefix + content, tuple(tags))
        if is_heading: self.current_paragraph = self.doc.add_heading(content, level=1)
        else:
            run = self.current_paragraph.add_run(prefix + content)
            run.bold, run.italic, run.underline = is_bold, is_italic, is_underline
            font = run.font; font.name, font.size = self.current_font_family, Pt(self.current_font_size)
        self.update_word_count(); self.textbox.see(tkinter.END)
    
    def handle_next_line(self, result):
        self.textbox.insert("end", "\n"); self.current_paragraph = self.doc.add_paragraph()
        self.current_paragraph.alignment = self.current_alignment; self.speak("New paragraph.")

    def handle_alignment(self, result):
        direction = result.get("direction").replace("centre", "center")
        alignment_map = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER, "right": WD_ALIGN_PARAGRAPH.RIGHT, "justify": WD_ALIGN_PARAGRAPH.JUSTIFY}
        self.current_alignment = alignment_map.get(direction, WD_ALIGN_PARAGRAPH.LEFT)
        self.current_paragraph.alignment = self.current_alignment
        try:
            cursor_pos = self.textbox.index(tkinter.INSERT)
            line_start, line_end = self.textbox.index(f"{cursor_pos} linestart"), self.textbox.index(f"{cursor_pos} lineend")
            for tag in ['left', 'center', 'right']: self.textbox.tag_remove(tag, line_start, line_end)
            self.textbox.tag_add(direction if direction != 'justify' else 'left', line_start, line_end)
            self.speak(f"Alignment set to {direction}.")
        except tkinter.TclError: self.speak("Could not apply alignment.")
        
    def handle_create_chart(self, result):
        chart_type, data = result.get("chart_type"), result.get("data")
        labels, values = [item.label.capitalize() for item in data], [item.value for item in data]
        if not labels or not values: self.speak("Couldn't find data for the chart."); return
        fig = Figure(figsize=(5, 4), dpi=100)
        ax = fig.add_subplot(111)
        if chart_type == "bar": ax.bar(labels, values)
        elif chart_type == "pie": ax.pie(values, labels=labels, autopct='%1.1f%%', startangle=90)
        elif chart_type == "line": ax.plot(labels, values, marker='o')
        ax.set_title(f"{chart_type.capitalize()} Chart"); fig.tight_layout()
        canvas = FigureCanvasTkAgg(fig, master=self.textbox); canvas.draw()
        self.textbox.insert("end", "\n"); self.textbox.window_create("end", window=canvas.get_tk_widget()); self.textbox.insert("end", "\n\n")
        chart_path = f"temp_chart_{int(time.time())}.png"
        fig.savefig(chart_path, bbox_inches='tight')
        self.doc.add_picture(chart_path, width=Inches(5.0)); os.remove(chart_path)
        self.current_paragraph = self.doc.add_paragraph(); self.speak(f"{chart_type.capitalize()} chart created.")
        
    def handle_create_table(self, result):
        rows, cols = result.get("rows"), result.get("cols")
        if not (rows and cols and 0 < rows < 20 and 0 < cols < 20): self.speak("Invalid table dimensions."); return
        table_frame = ctk.CTkFrame(self.textbox, fg_color="transparent")
        gui_cells = [[ctk.CTkEntry(table_frame, width=100, border_width=1) for _ in range(cols)] for _ in range(rows)]
        for r, row in enumerate(gui_cells):
            for c, cell in enumerate(row): cell.grid(row=r, column=c, sticky="nsew", padx=1, pady=1)
        self.textbox.insert("end", "\n"); self.textbox.window_create("end", window=table_frame); self.textbox.insert("end", "\n\n")
        docx_table = self.doc.add_table(rows=rows, cols=cols, style='Table Grid')
        self.active_tables.append({"gui": gui_cells, "docx": docx_table})
        self.current_paragraph = self.doc.add_paragraph(); self.speak(f"Created a {rows} by {cols} table.")

    def handle_write_to_table(self, result):
        if not self.active_tables: self.speak("No table found."); return
        content, row, col = result.get("content", ""), result.get("row"), result.get("col")
        try:
            target_table = self.active_tables[-1]
            gui_cell = target_table["gui"][row - 1][col - 1]; gui_cell.delete(0, "end"); gui_cell.insert(0, content)
            docx_cell = target_table["docx"].cell(row - 1, col - 1)
            docx_cell.text, p = "", docx_cell.paragraphs[0]; p.text, p.alignment = content, WD_ALIGN_PARAGRAPH.CENTER
            docx_cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            self.speak(f"Wrote to row {row}, column {col}.")
        except IndexError: self.speak("Invalid row or column number.")
        
    def handle_read_document(self, result):
        full_text = self.textbox.get("1.0", "end-1c")
        self.speak("Reading document. " + full_text if full_text.strip() else "The document is empty.")

    def handle_apply_format_to_selection(self, result): pass
    def handle_font_size(self, result): pass
    def handle_font_family(self, result={}): pass
    def handle_bullet_point(self, result): pass


if __name__ == "__main__":
    app = Talk2DocApp()
    app.textbox.tag_configure('bold', font=(app.current_font_family, app.current_font_size, 'bold'))
    app.textbox.tag_configure('italic', font=(app.current_font_family, app.current_font_size, 'italic'))
    app.textbox.tag_configure('underline', font=(app.current_font_family, app.current_font_size, 'underline'), underline=True)
    app.textbox.tag_configure('h1', font=(app.current_font_family, app.current_font_size + 4, 'bold'), spacing3=10)
    app.textbox.tag_configure('left', justify='left')
    app.textbox.tag_configure('center', justify='center')
    app.textbox.tag_configure('right', justify='right')
    app.textbox.tag_add('left', '1.0', 'end')
    app.mainloop()