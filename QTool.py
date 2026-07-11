import os, json, datetime, traceback
from tkinter import Tk, ttk, Label, Entry, Button, StringVar, DoubleVar, IntVar, Checkbutton, filedialog, messagebox, Toplevel, Text
from docx import Document

# Optional PDF conversion (works when MS Word installed on Windows/Mac)
try:
    from docx2pdf import convert as docx_to_pdf
    DOCX2PDF_AVAILABLE = True
except Exception:
    DOCX2PDF_AVAILABLE = False

SETTINGS_PATH = "settings.json"
TERMS_JSON_PATH = "terms.json"
TEMPLATE_PATH = "template.docx"

# ---------- Utilities ----------
def load_settings():
    with open(SETTINGS_PATH, "r", encoding="utf-8") as f:
        return json.load(f)

def load_terms_json():
    if os.path.exists(TERMS_JSON_PATH):
        with open(TERMS_JSON_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    # fallback defaults
    return {
        "transportation": "",
        "payment_terms": "",
        "valid_offer": "",
        "installation_period": "",
        "warranty": ""
    }

def ensure_output(path):
    os.makedirs(path, exist_ok=True)

# Replace placeholders in standard paragraphs and table cells
def replace_placeholders(doc: Document, mapping: dict):
    def repl_text_in_paragraph(paragraph, mapping):
        if not paragraph.text:
            return
        text = paragraph.text
        for k, v in mapping.items():
            if k in text:
                text = text.replace(k, v)
        # wipe runs and replace with a single run to avoid run-splitting issues
        for r in paragraph.runs:
            r.text = ""
        if paragraph.runs:
            paragraph.runs[0].text = text
        else:
            paragraph.add_run(text)

    for p in doc.paragraphs:
        repl_text_in_paragraph(p, mapping)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    repl_text_in_paragraph(p, mapping)

# This fills the right-side terms placeholders with multi-paragraph content
def fill_terms_from_json(doc: Document, terms_data: dict):
    placeholders = {
        "{{transportation}}": terms_data.get("transportation", ""),
        "{{payment_terms}}": terms_data.get("payment_terms", ""),
        "{{valid_offer}}": terms_data.get("valid_offer", ""),
        "{{installation_period}}": terms_data.get("installation_period", ""),
        "{{warranty}}": terms_data.get("warranty", "")
    }

    for table in doc.tables:
        # iterate over cells and if a right-cell contains placeholder, replace with paragraphs
        for row in table.rows:
            for idx, cell in enumerate(row.cells):
                text = cell.text or ""
                for ph, content in placeholders.items():
                    if ph in text:
                        # clear existing paragraphs in this cell
                        for p in list(cell.paragraphs):
                            p.text = ""
                        # split content into paragraphs on single newline; preserve blank lines
                        lines = content.splitlines()
                        # If content empty, leave cell blank
                        if not content.strip():
                            cell.paragraphs[0].text = ""
                        else:
                            # first paragraph gets first non-empty line, subsequent lines become new paragraphs
                            added = False
                            for line in lines:
                                # create a new paragraph for each line
                                cell.add_paragraph(line)
                                added = True
                            # remove the initial empty paragraph created by cell if it exists
                            if cell.paragraphs and not cell.paragraphs[0].text.strip():
                                try:
                                    cell._tc.remove(cell._tc.xpath('./w:p')[0])
                                except Exception:
                                    pass
                        break  # done with this cell (one placeholder per cell)

# ---------- Calculation ----------
def compute_totals(kw, price_per_kw, use_special_80k, manual_discount, gst_rate, special_amount):
    base = kw * price_per_kw
    inflated_extra = special_amount if use_special_80k else 0.0
    displayed_subtotal = base + inflated_extra
    dis_price_per_kw = displayed_subtotal / kw
    discount_special = inflated_extra
    discount_manual = max(0.0, manual_discount)
    total_discount = discount_special + discount_manual
    taxable_amount = max(0.0, base - discount_manual)
    gst_amount = round(taxable_amount * gst_rate, 2)
    grand_total = round(taxable_amount + gst_amount, 2)
    return {
        "base": round(base, 1),
        "inflated_extra": round(inflated_extra, 1),
        "displayed_subtotal": round(displayed_subtotal, 1),
        "dis_price_per_kw": round(dis_price_per_kw, 1),
        "discount_special": round(discount_special, 1),
        "discount_manual": round(discount_manual, 1),
        "total_discount": round(total_discount, 1),
        "taxable_amount": round(taxable_amount, 1),
        "gst_amount": round(gst_amount, 2),
        "grand_total": round(grand_total, 1)
    }

# ---------- GUI ----------
class QuoterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Solar Quotation Builder - Swain Softwares")
        self.settings = load_settings()
        ensure_output(self.settings.get("output_folder", "./output"))

        # Vars
        self.customer_name = StringVar()
        self.customer_address = StringVar()
        self.customer_phone = StringVar()
        self.kw = DoubleVar(value=0.0)
        self.price_per_kw = DoubleVar(value=38140.0)
        self.panel_type = StringVar()
        self.nos = IntVar()
        self.inverter_type = StringVar()
        self.make = StringVar()
        self.manual_discount = DoubleVar(value=0.0)
        self.use_special = IntVar(value=1)
        self.special_amount = DoubleVar(value=80000.0)

        # Layout
        r = 0
        Label(root, text="Customer Name").grid(row=r, column=0, sticky="w"); Entry(root, textvariable=self.customer_name, width=50).grid(row=r, column=1); r+=1
        Label(root, text="Customer Address").grid(row=r, column=0, sticky="w"); Entry(root, textvariable=self.customer_address, width=50).grid(row=r, column=1); r+=1
        Label(root, text="Customer Phone").grid(row=r, column=0, sticky="w"); Entry(root, textvariable=self.customer_phone, width=50).grid(row=r, column=1); r+=1
        Label(root, text="kW Requirement").grid(row=r, column=0, sticky="w"); Entry(root, textvariable=self.kw).grid(row=r, column=1, sticky="w"); r+=1
        Label(root, text="Price per kW (₹)").grid(row=r, column=0, sticky="w"); Entry(root, textvariable=self.price_per_kw).grid(row=r, column=1, sticky="w"); r+=1
        Label(root, text="Panel Type").grid(row=r, column=0, sticky="w"); Entry(root, textvariable=self.panel_type, width=50).grid(row=r, column=1); r+=1
        Label(root, text="nos").grid(row=r, column=0, sticky="w"); Entry(root, textvariable=self.nos, width=50).grid(row=r, column=1); r+=1
        Label(root, text="Inverter Type").grid(row=r, column=0, sticky="w"); ttk.Combobox(root, textvariable=self.inverter_type, values=["On-Grid", "Off-Grid"], state="readonly", width=47).grid(row=r, column=1); r+=1
        Label(root, text="make").grid(row=r, column=0, sticky="w"); Entry(root, textvariable=self.make, width=50).grid(row=r, column=1); r+=1
        Checkbutton(root, text="Apply special ₹", variable=self.use_special).grid(row=r, column=1, sticky="w"); Entry(root, textvariable=self.special_amount, width=10).grid(row=r, column=2, sticky="w"); r+=1
        Label(root, text="discount?").grid(row=r, column=3, sticky="w"); r+=1
        Label(root, text="Additional Manual Discount (₹)").grid(row=r, column=0, sticky="w"); Entry(root, textvariable=self.manual_discount).grid(row=r, column=1, sticky="w"); r+=1
        Button(root, text="Edit Terms & Conditions", command=self.edit_terms, bg="#3c0505", fg="white").grid(row=r, column=0, columnspan=2, sticky="we"); r+=1
        Button(root, text="Choose Template DOCX", command=self.pick_template).grid(row=r, column=0); Button(root, text="Choose Output Folder", command=self.pick_output).grid(row=r, column=1); r+=1
        Button(root, text="Generate Quotation", command=self.generate, bg="#053c12", fg="white").grid(row=r, column=0, columnspan=2, sticky="we"); r+=1

    def edit_terms(self):
            terms_data = load_terms_json()
            win = Toplevel(self.root)       
            win.title("Edit Terms & Conditions")

            fields = {
                "Transportation": "transportation",
                "Payment Terms": "payment_terms",
                "Valid Offer": "valid_offer",
                "Installation Period": "installation_period",
                "Warranty": "warranty"
            }

            self.term_text_widgets = {}

            r = 0
            for label, key in fields.items():
                Label(win, text=label).grid(row=r, column=0, sticky="nw")
                txt = Text(win, width=60, height=5, wrap="word")
                txt.grid(row=r, column=1, padx=5, pady=2)
                txt.insert("1.0", terms_data.get(key, ""))
                self.term_text_widgets[key] = txt
                r += 1

            def save_and_close():
                new_terms = {}
                for key, txt in self.term_text_widgets.items():
                    val = txt.get("1.0", "end-1c")  # get text without trailing newline
                    new_terms[key] = val.replace("\r\n", "\n")  # normalize newlines
                with open(TERMS_JSON_PATH, "w", encoding="utf-8") as f:
                    json.dump(new_terms, f, indent=2, ensure_ascii=False)
                messagebox.showinfo("Saved", "Terms & Conditions updated.")
                win.destroy()

            Button(win, text="Save", command=save_and_close, bg="#003d16", fg="white").grid(row=r, column=0, columnspan=2, pady=10)

    def pick_template(self):
        path = filedialog.askopenfilename(filetypes=[("Word Template", "*.docx")])
        if path:
            global TEMPLATE_PATH
            TEMPLATE_PATH = path
            messagebox.showinfo("Template", f"Using template:\n{path}")

    def pick_output(self):
        path = filedialog.askdirectory()
        if path:
            self.settings["output_folder"] = path
            with open(SETTINGS_PATH, "w", encoding="utf-8") as f:
                json.dump(self.settings, f, indent=2)
            messagebox.showinfo("Output", f"Output folder set to:\n{path}")

    def generate(self):
        try:
            s = self.settings
            gst_rate = float(s.get("gst_rate", 0.138))
            out_dir = s.get("output_folder", "./output")
            ensure_output(out_dir)

            name = self.customer_name.get().strip()
            if not name:
                messagebox.showerror("Error", "Customer name is required.")
                return
            addr = self.customer_address.get().strip()
            phone = self.customer_phone.get().strip()
            kw = float(self.kw.get())
            ppk = float(self.price_per_kw.get())
            panel = self.panel_type.get().strip()
            inverter = self.inverter_type.get().strip()
            manual_disc = float(self.manual_discount.get())
            special = bool(self.use_special.get())
            special_amount = float(self.special_amount.get()) if special else 0

            totals = compute_totals(kw, ppk, special, manual_disc, gst_rate, special_amount)

            if not os.path.exists(TEMPLATE_PATH):
                messagebox.showerror("Missing Template", f"Cannot find template: {TEMPLATE_PATH}")
                return
            doc = Document(TEMPLATE_PATH)

            # load JSON terms and fill them into the right-hand cells
            terms_data = load_terms_json()
            fill_terms_from_json(doc, terms_data)

            # generic mapping for other placeholders
            today = datetime.datetime.now().strftime("%d/%m/%Y")
            mapping = {
                "{{company_name}}": s.get("company_name", ""),
                "{{company_address}}": s.get("company_address", ""),
                "{{company_phone}}": s.get("company_phone", ""),
                "{{company_email}}": s.get("company_email", ""),
                "{{customer_name}}": name,
                "{{customer_address}}": addr,
                "{{customer_phone}}": phone,
                "{{date}}": today,
                "{{kw}}": f"{kw:.2f}",
                "{{price_per_kw}}": f"{ppk:,.2f}",
                "{{base_subtotal}}": f"{totals['base']:,.2f}",
                "{{inflated_extra}}": f"{totals['inflated_extra']:,.2f}",
                "{{displayed_subtotal}}": f"{totals['displayed_subtotal']:,.2f}",
                "{{discount_manual}}": f"{totals['discount_manual']:,.2f}",
                "{{discount_special}}": f"{totals['discount_special']:,.2f}",
                "{{total_discount}}": f"{totals['total_discount']:,.2f}",
                "{{taxable_amount}}": f"{totals['taxable_amount']:,.2f}",
                "{{gst_rate}}": f"{gst_rate*100:.1f}%",
                "{{gst_amount}}": f"{totals['gst_amount']:,.2f}",
                "{{grand_total}}": f"{totals['grand_total']:,.2f}",
                "{{panel_type}}": panel,
                "{{inverter_type}}": inverter,
                "{{scope_first_line}}": panel if panel else "On-Grid Solar System"
            }

            replace_placeholders(doc, mapping)

            safe_name = "".join([c for c in name if c.isalnum() or c in (" ", "_", "-")]).strip().replace(" ", "_")
            filename_base = f"{safe_name}_{int(round(kw))}kW"
            out_docx = os.path.join(out_dir, f"{filename_base}.docx")
            out_pdf = os.path.join(out_dir, f"{filename_base}.pdf")

            doc.save(out_docx)

            made_pdf = False
            msg = ""
            if s.get("pdf_engine", "docx2pdf") == "docx2pdf" and DOCX2PDF_AVAILABLE:
                try:
                    docx_to_pdf(out_docx, out_pdf)
                    made_pdf = True
                    msg = "PDF created."
                except Exception as e:
                    msg = f"PDF conversion failed: {e}"

            if made_pdf:
                messagebox.showinfo("Success", f"Created:\n{out_pdf}\n\n{msg}")
            else:
                messagebox.showwarning("Partial Success", f"Saved Word file:\n{out_docx}\n\nPDF not created automatically.\n{msg or 'You can convert DOCX to PDF manually.'}")

        except Exception as e:
            traceback.print_exc()
            messagebox.showerror("Error", f"Generation failed:\n{e}")

def main():
    if not os.path.exists(SETTINGS_PATH):
        messagebox.showerror("Missing settings.json", "Create settings.json first (see docs).")
        return
    root = Tk()
    root.iconbitmap("appicon.ico")
    app = QuoterApp(root)
    root.mainloop()

if __name__ == "__main__":
    main()
