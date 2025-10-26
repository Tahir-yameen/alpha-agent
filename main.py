from decouple import config
import tkinter as tk
from tkinter import ttk
from tkinter import filedialog, messagebox, scrolledtext
import os
import pytesseract
from PIL import Image
import fitz
import docx
import sqlite3
import json
import re
import logging
import threading
from datetime import datetime

# ----------------- Configuration -----------------
TESSERACT_PATH = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
pytesseract.pytesseract.tesseract_cmd = TESSERACT_PATH
GEMINI_API_KEY = config("GEMINI_API_KEY", default="")

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger("AlphaAgentUI")

# ----------------- Gemini LLM -----------------
def call_gemini_extract(text: str) -> dict:
    try:
        import google.generativeai as genai
        genai.configure(api_key=GEMINI_API_KEY)

        prompt = f"""
You are an extremely reliable extraction assistant specialized in trade documents
(invoices, packing lists, bills of lading). Extract ALL fields you can find from
the given document text. Output only valid JSON. Format must be a JSON object
where each key maps to a list of strings (even if there is only one value).
Normalize the label "Exporter" to "Shipper". Keep numeric fields and measurements as-is.
If a value cannot be parsed cleanly, still include its raw text.

Example output:
{{ "Shipper": ["ABC EXPORTS LTD"], "Consignee": ["..."], "Invoice No": ["INV-123"] }}

Document text:
\"\"\"{text}\"\"\"
Return only the JSON object (no commentary).
"""
        logger.info("Calling Gemini (LLM) to extract fields...")
        response = genai.generate_text(model="gemini-1.0", prompt=prompt, max_output_tokens=1500)

        # Extract textual content
        content = getattr(response, "text", str(response))
        jmatch = re.search(r"(\{[\s\S]*\})", content)
        if not jmatch:
            raise ValueError("No JSON found in LLM response.")
        parsed = json.loads(jmatch.group(1))

        # Ensure all values are lists
        for k, v in list(parsed.items()):
            if isinstance(v, str):
                parsed[k] = [v]
            elif isinstance(v, (int, float)):
                parsed[k] = [str(v)]
            elif isinstance(v, list):
                parsed[k] = [str(x) for x in v]
            else:
                parsed[k] = [str(v)]

        # Normalize Exporter -> Shipper
        if "Exporter" in parsed and "Shipper" not in parsed:
            parsed["Shipper"] = parsed.pop("Exporter")
        return parsed

    except Exception as e:
        logger.exception("Gemini call failed or not available: %s", e)
        raise

# ----------------- Regex fallback extraction -----------------
def regex_extract_all(text: str) -> dict:
    extracted = {}
    label_map = {
        r"\bExporter\b": "Shipper",
        r"\bShipper\b": "Shipper",
        r"\bConsignee\b": "Consignee",
        r"\bNotify Party\b": "Notify Party",
        r"\bInvoice No(?:\.|umber)?\b": "Invoice No",
        r"\bInvoice Date\b": "Invoice Date",
        r"\bBill of Lading\b": "Bill of Lading",
        r"\bBL No\b": "Bill of Lading",
        r"\bContainer No\b": "Container No",
        r"\bSeal No\b": "Seal No",
        r"\bGross Weight\b": "Gross Weight",
        r"\bNet Weight\b": "Net Weight",
        r"\bTotal\b": "Total",
        r"\bCurrency\b": "Currency",
        r"\bHS Code\b": "HS Code",
        r"\bQuantity\b": "Quantity",
        r"\bDescription\b": "Description",
        r"\bVessel\b": "Vessel",
        r"\bPort of Loading\b": "Port of Loading",
        r"\bPort of Discharge\b": "Port of Discharge",
        r"\bCountry of Origin\b": "Country of Origin",
        r"\bIncoterm\b": "Incoterm",
        r"\bPO No\b": "PO No",
    }

    lines = text.splitlines()
    for line in lines:
        line = line.strip()
        if not line:
            continue
        # Key:Value pattern
        if ":" in line:
            parts = line.split(":")
            key = parts[0].strip()
            value = ":".join(parts[1:]).strip()
            canonical = next((v for pat, v in label_map.items() if re.search(pat, key, re.IGNORECASE)), key)
            extracted.setdefault(canonical, []).append(value)
            continue
        # KEY VALUE separated by spaces/tabs
        if re.search(r"\s{2,}|\t", line):
            parts = re.split(r"\s{2,}|\t", line)
            if len(parts) >= 2:
                extracted.setdefault(parts[0].strip(), []).append(" ".join(parts[1:]).strip())
                continue
        # Inline invoice
        m = re.search(r"(Invoice No|Invoice Number|Inv No)\s*[:\-]?\s*(\S+)", line, re.IGNORECASE)
        if m:
            extracted.setdefault("Invoice No", []).append(m.group(2).strip())
        # Email & Phone
        for e in re.findall(r"[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+", line):
            extracted.setdefault("Email", []).append(e)
        for p in re.findall(r"(\+?\d[\d\-\s]{6,}\d)", line):
            extracted.setdefault("Phone", []).append(re.sub(r"\s+", " ", p).strip())

    # Address heuristic
    addr_pat = re.compile(r".*(street|st\.|road|rd|avenue|ave|lane|blvd|p\.o\.|po box|city|province|country).*", re.IGNORECASE)
    for i, line in enumerate(lines):
        if addr_pat.match(line):
            block = [line.strip()]
            for j in range(1, 4):
                if i + j < len(lines):
                    nxt = lines[i + j].strip()
                    if nxt:
                        block.append(nxt)
                    else:
                        break
            extracted.setdefault("Address", []).append(", ".join(block))

    # Deduplicate values
    for k in extracted.keys():
        seen = set()
        out = []
        for v in extracted[k]:
            s = v.strip()
            if s and s not in seen:
                seen.add(s)
                out.append(s)
        extracted[k] = out

    # Normalize Exporter -> Shipper
    if "Exporter" in extracted and "Shipper" not in extracted:
        extracted["Shipper"] = extracted.pop("Exporter")
    return extracted

# ----------------- Alpha Agent UI -----------------
class AlphaAgentUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Alpha - Your Friendly AI Assistant")
        self.center_window(self.root, 820, 640)
        self.root.configure(bg="#f0f4f7")

        # Header
        tk.Label(root, text="👋 Hello, I'm Alpha!", font=("Times new roman", 20, "bold"),
                 fg="#ffffff", bg="#4a90e2", pady=10).pack(fill=tk.X)

        # Intro
        tk.Label(root,
                 text="Upload an image, PDF or Word document and I’ll extract ALL fields I can find.",
                    #   "If Gemini (LLM) is available I will use it; otherwise a regex fallback will be used.",
                 font=("Times new roman", 15), bg="#f0f4f7", fg="#333333", pady=10).pack()

        # Buttons
        btn_frame = tk.Frame(root, bg="#f0f4f7"); btn_frame.pack(pady=6)
        tk.Button(btn_frame, text="📁 Upload File", font=("Times new roman", 12, "bold"),
                  bg="#28a745", fg="white", padx=16, pady=8, command=self.upload_file).grid(row=0, column=0, padx=6)
        tk.Button(btn_frame, text="📊 View Saved Data", font=("Times new roman", 12),
                  bg="#007bff", fg="white", padx=16, pady=8, command=self.view_saved_data).grid(row=0, column=2, padx=6)

        # Log area
        self.log_area = scrolledtext.ScrolledText(root, width=96, height=24, font=("Courier", 10), bg="white", fg="black")
        self.log_area.pack(pady=10)
        self.log("Alpha: Ready to analyze your file. Please upload something.")

        # DB
        self.init_db()
        self.current_document_name = "unknown"

    def center_window(self, window, width, height):
        screen_width = window.winfo_screenwidth()
        screen_height = window.winfo_screenheight()
        x = (screen_width // 2) - (width // 2)
        y = (screen_height // 2) - (height // 2)
        window.geometry(f'{width}x{height}+{x}+{y}')

    # -------- Utility --------
    def log(self, message: str):
        self.log_area.config(state="normal")
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        self.log_area.insert(tk.END, f"[{ts}] {message}\n")
        self.log_area.config(state="disabled")
        self.log_area.yview(tk.END)
        logger.info(message)

    # -------- Database --------
    def init_db(self):
        self.conn = sqlite3.connect("alpha_data.db")
        self.cursor = self.conn.cursor()
        self.cursor.execute("""
            CREATE TABLE IF NOT EXISTS saved_fields (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                document_name TEXT,
                field_name TEXT NOT NULL,
                field_value TEXT NOT NULL
            )
        """)
        self.conn.commit()
        self.log("Alpha: ✅ Database initialized.")

    # -------- File Upload / Analyze --------
    def upload_file(self):
        file_path = filedialog.askopenfilename(
            title="Select a file",
            filetypes=[("All Supported", "*.png *.jpg *.jpeg *.pdf *.docx"),
                       ("Image Files", "*.png *.jpg *.jpeg"),
                       ("PDF Files", "*.pdf"),
                       ("Word Documents", "*.docx")])
        if file_path:
            self.log(f"Alpha: 📄 File selected: {os.path.basename(file_path)}")
            self.log("Alpha: 🔍 Analyzing in process...")
            threading.Thread(target=self._analyze_worker, args=(file_path,), daemon=True).start()

    def _analyze_worker(self, file_path, silent=False):
        try:
            self.analyze_file(file_path)
        except Exception as e:
            self.log(f"Alpha: ❌ Error during analysis - {e}")
            if not silent:
                try:
                    messagebox.showerror("Analysis Error", str(e))
                except Exception:
                    logger.exception("Failed to show messagebox on thread.")

    def analyze_file(self, file_path: str):
        ext = os.path.splitext(file_path)[1].lower()
        text = ""
        if ext in [".png", ".jpg", ".jpeg"]:
            text = self.analyze_image(file_path)
        elif ext == ".pdf":
            text = self.analyze_pdf(file_path)
        elif ext == ".docx":
            text = self.analyze_docx(file_path)
        else:
            self.log("Alpha: ❌ Unsupported file type."); return

        if text.strip():
            self.log("Alpha: ✅ Text extracted from document.")
            parsed = regex_extract_all(text)
            self.current_document_name = os.path.basename(file_path)

            if not parsed:
                self.log("Alpha: ⚠️ No structured fields found; opening raw text editor.")
                self.show_field_editor_from_text(text, self.current_document_name)
            else:
                self.log("Alpha: ✅ All fields are extracted after scan.")
                self.show_field_editor_from_dict(parsed, self.current_document_name)
        else:
            self.log("Alpha: ⚠️ No text found in the file.")

    def analyze_image(self, path: str) -> str:
        self.log("Alpha: 🔎 Performing OCR on image...")
        try:
            img = Image.open(path).convert("RGB")
            return pytesseract.image_to_string(img)
        except Exception as e:
            self.log(f"Alpha: OCR failed: {e}"); return ""

    def analyze_pdf(self, path: str) -> str:
        self.log("Alpha: 📚 Extracting text from PDF...")
        try:
            doc = fitz.open(path)
            text = "\n".join([page.get_text() for page in doc])
            doc.close()
            return text
        except Exception as e:
            self.log(f"Alpha: PDF extraction failed: {e}"); return ""

    def analyze_docx(self, path: str) -> str:
        self.log("Alpha: 📝 Reading Word document...")
        try:
            doc = docx.Document(path)
            return "\n".join([para.text for para in doc.paragraphs if para.text.strip()])
        except Exception as e:
            self.log(f"Alpha: Reading DOCX failed: {e}"); return ""

    # -------- Field Editors --------
    def show_field_editor_from_dict(self, parsed: dict, document_name: str):
        # editor = tk.Toplevel(self.root)
        # editor.title("Review Extracted Fields")
        # editor.geometry("800x600")
        # editor.configure(bg="#f4f6fb")
        editor = tk.Toplevel(self.root)
        editor.title("Review Extracted Fields")
        self.center_window(editor, 800, 600)
        editor.configure(bg="#f4f6fb")
        editor.grab_set(); editor.focus_force()

        # Header
        tk.Label(editor, text=f"Document Fields - {document_name}", bg="#2b5797", fg="white",
                 font=("Segoe UI", 16, "bold"), pady=10).pack(fill="x")

        # Scrollable area
        container = tk.Frame(editor, bg="white", relief="groove", bd=2); container.pack(fill="both", expand=True, padx=10, pady=10)
        canvas = tk.Canvas(container, bg="white"); scrollbar = tk.Scrollbar(container, orient="vertical", command=canvas.yview)
        scroll_frame = tk.Frame(canvas, bg="white")
        scroll_frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=scroll_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True); scrollbar.pack(side="right", fill="y")

        # Fields
        field_entries = []
        row = 0
        for key, values in parsed.items():
            for value in values:
                tk.Label(scroll_frame, text=key, anchor="w", bg="white", font=("Segoe UI", 10)).grid(row=row, column=0, sticky="w", padx=8, pady=4)
                entry = tk.Entry(scroll_frame, width=60, font=("Segoe UI", 10)); entry.insert(0, value)
                entry.grid(row=row, column=1, padx=8, pady=4)
                field_entries.append((key, entry)); row += 1

        # Footer buttons
        footer = tk.Frame(editor, bg="#f4f6fb"); footer.pack(fill="x", pady=10)
        tk.Button(footer, text="Save Fields", bg="#2b5797", fg="white", font=("Segoe UI", 10, "bold"),
                  padx=15, pady=5, command=lambda: self.save_fields_to_db(document_name, editor, field_entries)).pack(side="right", padx=10)
        tk.Button(footer, text="Cancel", bg="#550c49", fg="white", font=("Segoe UI", 10),
                  padx=15, pady=5, command=lambda: editor.destroy()).pack(side="right", padx=10)
        tk.Button(footer, text="Clear All", bg="#d9534f", fg="white", font=("Segoe UI", 10),
                  padx=15, pady=5, command=lambda: [e.delete(0, tk.END) for _, e in field_entries]).pack(side="left", padx=10)

        self.log("Alpha: ✅ Fields ready for review.")

    def show_field_editor_from_text(self, text: str, document_name: str):
        editor = tk.Toplevel(self.root)
        editor.title("Edit & Enter Fields"); self.center_window(editor, 800, 600); editor.configure(bg="#ffffff")
        editor.grab_set(); editor.focus_force()
        tk.Label(editor, text=f"Edit text into KEY: VALUE pairs (document: {document_name}):",
                 bg="white", font=("Times new roman", 12)).pack(pady=10)
        fields_text = scrolledtext.ScrolledText(editor, width=85, height=28); fields_text.pack(padx=10, pady=5)
        preview = text[:4000].strip()
        fields_text.insert(tk.END, "# Please enter as KEY: VALUE (one per line). Lines starting with # are ignored.\n\n"
                                     f"--- Document preview ---\n{preview}\n")
        tk.Button(editor, text="💾 Save to Database", bg="#28a745", fg="white", font=("Times new roman", 12, "bold"),
                  command=lambda: self.save_fields_to_db(document_name, editor=editor, fields_text=fields_text)).pack(pady=10)

    # -------- Save to DB --------
    def save_fields_to_db(self, document_name: str, editor=None, field_entries=None, fields_text=None):
        saved = 0
        if field_entries:
            for key, entry in field_entries:
                val = entry.get().strip()
                if key and val:
                    self.cursor.execute("INSERT INTO saved_fields (document_name, field_name, field_value) VALUES (?, ?, ?)",
                                        (document_name, key, val)); saved += 1
        elif fields_text:
            raw_text = fields_text.get("1.0", tk.END).strip()
            for line in raw_text.splitlines():
                if ":" in line and not line.strip().startswith("#"):
                    key, val = line.split(":", 1)
                    key, val = key.strip(), val.strip()
                    if key and val:
                        self.cursor.execute("INSERT INTO saved_fields (document_name, field_name, field_value) VALUES (?, ?, ?)",
                                            (document_name, key, val)); saved += 1
        else:
            messagebox.showwarning("No Data", "No fields provided to save."); return
        self.conn.commit()
        messagebox.showinfo("Saved", f"{saved} fields saved successfully!")
        self.log(f"Alpha: ✅ {saved} fields saved to database.")
        if editor: editor.destroy()

    # -------- View saved data --------
    def view_saved_data(self):
        self.cursor.execute("SELECT document_name, field_name, field_value FROM saved_fields ORDER BY id DESC")
        records = self.cursor.fetchall()

        viewer = tk.Toplevel(self.root)
        viewer.title("📊 Saved Fields")
        self.center_window(viewer, 800, 600)
        viewer.configure(bg="#f4f6fb")
        viewer.grab_set()
        viewer.focus_force()

        # Header
        header = tk.Frame(viewer, bg="#2b5797", height=60)
        header.pack(fill="x")
        tk.Label(
            header,
            text="Saved Fields Database",
            bg="#2b5797",
            fg="white",
            font=("Segoe UI", 16, "bold"),
            pady=15
        ).pack()

        # If no records
        if not records:
            tk.Label(viewer, text="No data saved yet.", font=("Times new roman", 12), bg="#f4f6fb").pack(pady=20)
            return

        # Search / Filter Frame
        search_frame = tk.Frame(viewer, bg="#f4f6fb")
        search_frame.pack(fill="x", padx=10, pady=5)

        tk.Label(search_frame, text="Search:", font=("Segoe UI", 10), bg="#f4f6fb").pack(side="left")
        search_var = tk.StringVar()
        search_entry = tk.Entry(search_frame, textvariable=search_var, width=40, font=("Segoe UI", 10))
        search_entry.pack(side="left", padx=5)

        # Treeview frame
        tree_frame = tk.Frame(viewer)
        tree_frame.pack(fill="both", expand=True, padx=10, pady=5)

        columns = ("document_name", "field_name", "field_value")
        tree = ttk.Treeview(tree_frame, columns=columns, show="headings", selectmode="browse")
        tree.heading("document_name", text="Document Name")
        tree.heading("field_name", text="Field Name")
        tree.heading("field_value", text="Field Value")

        tree.column("document_name", width=200, anchor="w")
        tree.column("field_name", width=180, anchor="w")
        tree.column("field_value", width=550, anchor="w")

        # Scrollbars
        vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(tree_frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        vsb.pack(side="right", fill="y")
        hsb.pack(side="bottom", fill="x")
        tree.pack(fill="both", expand=True)

        # Insert data
        for doc, name, value in records:
            tree.insert("", "end", values=(doc, name, value))

        # Search/filter functionality
        def filter_tree(*args):
            search_term = search_var.get().lower()
            tree.delete(*tree.get_children())
            for doc, name, value in records:
                if search_term in doc.lower() or search_term in name.lower() or search_term in value.lower():
                    tree.insert("", "end", values=(doc, name, value))

        search_var.trace_add("write", filter_tree)

        # Double-click to view full field value
        def show_full_value(event):
            selected = tree.focus()
            if selected:
                doc, field, value = tree.item(selected, "values")
                popup = tk.Toplevel(viewer)
                popup.title(f"{field} (Full Text)")
                popup.geometry("650x400")
                popup.grab_set()
                tk.Label(popup, text=f"Document: {doc}\nField: {field}", font=("Segoe UI", 12, "bold")).pack(pady=10)
                txt = scrolledtext.ScrolledText(popup, wrap="word", font=("Segoe UI", 10))
                txt.pack(fill="both", expand=True, padx=10, pady=10)
                txt.insert(tk.END, value)
                txt.config(state="disabled")

        tree.bind("<Double-1>", show_full_value)

        # Footer with Close button
        footer = tk.Frame(viewer, bg="#f4f6fb")
        footer.pack(fill="x", pady=10)
        tk.Button(
            footer,
            text="Close",
            bg="#2b5797",
            fg="white",
            font=("Segoe UI", 10, "bold"),
            padx=15,
            pady=5,
            command=viewer.destroy
        ).pack(side="right", padx=10)

    # -------- Cleanup --------
    def close(self):
        try: self.conn.close()
        except Exception: pass

# ----------------- Run -----------------
if __name__ == "__main__":
    root = tk.Tk()
    app = AlphaAgentUI(root)
    root.protocol("WM_DELETE_WINDOW", lambda: (app.close(), root.destroy()))
    root.mainloop()
