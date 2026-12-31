# -*- coding: utf-8 -*-
"""محرر Word و Excel بالأوامر الصوتية، بدون إنترنت."""
import os, re, sys, time, shutil, queue, threading
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog
import numpy as np
import sounddevice as sd
import pythoncom
import win32com.client
from faster_whisper import WhisperModel
from commands import parse, number, column

BASE = os.path.dirname(sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__))
BACKUPS = os.path.join(os.path.expanduser("~"), "VoiceOfficeBackups")
RATE = 16000
HINT = "اكتب، احفظ، تراجع، خلي الخط عريض، وسط النص، ادرج صورة، ادرج جدول، اجمع العمود، امسح."

def rgb(r, g, b):
    return r + g * 256 + b * 65536

COLORS = {"احمر": (rgb(255,0,0), 6), "ازرق": (rgb(0,0,255), 2), "اخضر": (rgb(0,150,0), 4),
          "اصفر": (rgb(255,255,0), 7), "اسود": (0, 1), "ابيض": (rgb(255,255,255), 8)}

class Failed(Exception):
    pass

def need(value, message):
    if value is None:
        raise Failed(message)
    return value

def color(name):
    name = name[2:] if name.startswith("ال") else name
    return need(COLORS.get(name), "لون غير معروف: " + name)

class Speller:
    """تدقيق إملائي بمدقق Word نفسه (بدون إنترنت)، ويخدم Word و Excel."""
    def __init__(self):
        self.app = self.doc = None

    def fix(self, text, language, ui):
        if self.app is None:
            self.app = win32com.client.DispatchEx("Word.Application")
            self.app.Visible = False
            self.doc = self.app.Documents.Add()
        r = self.doc.Content
        r.Text = text
        r.LanguageID = language
        r.NoProofing = False
        errors = [(e.Text.strip(), [s.Name for s in e.GetSpellingSuggestions()][:5])
                  for e in r.SpellingErrors]
        for wrong, suggestions in errors:
            right = ui.ask_word(wrong, suggestions)
            if right:
                text = re.sub(r"(?<!\w)" + re.escape(wrong) + r"(?!\w)", lambda m: right, text, count=1)
        return text

    def close(self):
        if self.app is not None:
            try:
                self.app.Quit(False)
            except Exception:
                pass

class Word:
    def __init__(self, path):
        self.app = win32com.client.DispatchEx("Word.Application")
        self.app.Visible = True
        self.doc = self.app.Documents.Open(path)

    def image(self):
        sel = self.app.Selection
        if sel.InlineShapes.Count:
            return sel.InlineShapes(1)
        if self.doc.InlineShapes.Count:
            return self.doc.InlineShapes(self.doc.InlineShapes.Count)
        if self.doc.Shapes.Count:
            return self.doc.Shapes(self.doc.Shapes.Count)
        raise Failed("لا توجد صورة في الملف")

    def run(self, action, a, ui):
        self.doc.Activate()
        d, s = self.doc, self.app.Selection
        if action == "write": s.TypeText(a[0] + " ")
        elif action == "newline": s.TypeParagraph()
        elif action == "replace":
            d.Content.Find.Execute(a[0], False, False, False, False, False, True, 1, False, a[1], 2)
        elif action == "save": d.Save()
        elif action == "undo": d.Undo()
        elif action == "redo": d.Redo()
        elif action == "print":
            if ui.confirm("طباعة الملف؟"): d.PrintOut()
        elif action == "pdf": d.ExportAsFixedFormat(os.path.splitext(d.FullName)[0] + ".pdf", 17)
        elif action == "select_all": d.Content.Select()
        elif action == "select_line": s.Expand(5)
        elif action == "select_paragraph": s.Expand(4)
        elif action == "select_text":
            r = d.Content
            if not r.Find.Execute(a[0]): raise Failed("لم أجد: " + a[0])
            r.Select()
        elif action == "goto_start": s.HomeKey(6)
        elif action == "goto_end": s.EndKey(6)
        elif action == "bold": s.Font.Bold = True; s.Font.BoldBi = True
        elif action == "italic": s.Font.Italic = True; s.Font.ItalicBi = True
        elif action == "underline": s.Font.Underline = 1
        elif action == "font_bigger": s.Font.Grow()
        elif action == "font_smaller": s.Font.Shrink()
        elif action == "font_size":
            n = need(number(a[0]), "لم أفهم الحجم"); s.Font.Size = n; s.Font.SizeBi = n
        elif action == "font_name": s.Font.Name = a[0]; s.Font.NameBi = a[0]
        elif action == "color": s.Font.Color = color(a[0])[0]
        elif action == "highlight": s.Range.HighlightColorIndex = color(a[0])[1]
        elif action.startswith("align_"):
            v = {"align_left": 0, "align_center": 1, "align_right": 2, "align_justify": 3}[action]
            # في الفقرة العربية (RTL) يعكس Word معنى اليمين واليسار
            if s.ParagraphFormat.ReadingOrder == 0 and v in (0, 2): v = 2 - v
            s.ParagraphFormat.Alignment = v
        elif action == "heading1": s.Style = -2
        elif action == "heading2": s.Style = -3
        elif action == "normal": s.Style = -1
        elif action == "bullets": s.Range.ListFormat.ApplyBulletDefault()
        elif action == "numbering": s.Range.ListFormat.ApplyNumberDefault()
        elif action == "picture":
            f = ui.pick_image()
            if f: s.InlineShapes.AddPicture(f, False, True)
        elif action == "table":
            rows = need(number(a[0]), "لم أفهم عدد الصفوف")
            cols = need(number(a[1]), "لم أفهم عدد الأعمدة")
            s.Collapse(0)
            d.Tables.Add(s.Range, rows, cols).Borders.Enable = True
        elif action == "page_break": s.InsertBreak(7)
        elif action == "page_numbers": d.Sections(1).Footers(1).PageNumbers.Add(1)
        elif action == "landscape": d.PageSetup.Orientation = 1
        elif action == "portrait": d.PageSetup.Orientation = 0
        elif action in ("img_bigger", "img_smaller"):
            i = self.image(); k = 1.2 if action == "img_bigger" else 0.8
            w, h = i.Width, i.Height
            i.LockAspectRatio = 0; i.Width = w * k; i.Height = h * k
        elif action == "img_rotate":
            i = self.image()
            if not hasattr(i, "IncrementRotation"): i = i.ConvertToShape()
            i.IncrementRotation(90)
        elif action == "img_delete": self.image().Delete()
        elif action == "img_crop":
            i = self.image(); p = i.PictureFormat; x, y = i.Width * .05, i.Height * .05
            p.CropLeft += x; p.CropRight += x; p.CropTop += y; p.CropBottom += y
        elif action in ("img_brighter", "img_darker"):
            p = self.image().PictureFormat; k = .1 if action == "img_brighter" else -.1
            p.Brightness = min(1, max(0, p.Brightness + k))
        elif action == "img_gray": self.image().PictureFormat.ColorType = 2
        elif action == "delete":
            if s.Start == s.End: raise Failed("حدد النص أولاً")
            s.Delete()
        else: raise Failed("هذا الأمر خاص بـ Excel")

class Excel:
    def __init__(self, path):
        self.app = win32com.client.DispatchEx("Excel.Application")
        self.app.Visible = True
        self.wb = self.app.Workbooks.Open(path)

    def image(self):
        try:
            return self.app.Selection.ShapeRange.Item(1)
        except Exception:
            shapes = self.app.ActiveSheet.Shapes
            for n in range(shapes.Count, 0, -1):
                if shapes.Item(n).Type in (11, 13):
                    return shapes.Item(n)
        raise Failed("لا توجد صورة في الورقة")

    def run(self, action, a, ui):
        self.wb.Activate()
        x, ws = self.app, self.app.ActiveSheet
        c, s = x.ActiveCell, x.Selection
        col = lambda v: need(column(v), "لم أفهم اسم العمود: " + v)
        if action == "write":
            n = number(a[0]); c.Value = a[0] if n is None else n
        elif action == "newline": ws.Cells(c.Row + 1, c.Column).Select()
        elif action == "replace": ws.Cells.Replace(a[0], a[1], 2)
        elif action == "save": self.wb.Save()
        elif action in ("undo", "redo"):
            raise Failed("Excel لا يسمح بالتراجع عن أوامر البرامج. استخدم النسخة الاحتياطية.")
        elif action == "print":
            if ui.confirm("طباعة الورقة؟"): ws.PrintOut()
        elif action == "pdf": self.wb.ExportAsFixedFormat(0, os.path.splitext(self.wb.FullName)[0] + ".pdf")
        elif action == "select_all": ws.UsedRange.Select()
        elif action == "select_line": c.EntireRow.Select()
        elif action == "select_text":
            found = ws.Cells.Find(a[0])
            if found is None: raise Failed("لم أجد: " + a[0])
            found.Select()
        elif action == "goto_start": ws.Range("A1").Select()
        elif action == "goto_end": ws.Cells.SpecialCells(11).Select()
        elif action == "cell":
            ws.Range(col(a[0]) + str(need(number(a[1]), "لم أفهم رقم الصف"))).Select()
        elif action == "cell1": ws.Range(a[0].upper()).Select()
        elif action == "select_column": ws.Columns(col(a[0])).Select()
        elif action == "select_row": ws.Rows(need(number(a[0]), "لم أفهم رقم الصف")).Select()
        elif action in ("sum", "average"):
            L = col(a[0])
            last = ws.Cells(ws.Rows.Count, L).End(-4162).Row
            f = "SUM" if action == "sum" else "AVERAGE"
            if str(ws.Range(f"{L}{last}").Formula).upper().startswith(("=SUM", "=AVERAGE")):
                raise Failed("آخر خلية فيها مجموع أو متوسط. امسحها أولاً.")
            ws.Range(f"{L}{last + 1}").Formula = f"={f}({L}1:{L}{last})"
        elif action == "bold": s.Font.Bold = True
        elif action == "italic": s.Font.Italic = True
        elif action == "underline": s.Font.Underline = 2
        elif action == "font_bigger": s.Font.Size = c.Font.Size + 2
        elif action == "font_smaller": s.Font.Size = max(1, c.Font.Size - 2)
        elif action == "font_size": s.Font.Size = need(number(a[0]), "لم أفهم الحجم")
        elif action == "font_name": s.Font.Name = a[0]
        elif action == "color": s.Font.Color = color(a[0])[0]
        elif action == "highlight": s.Interior.Color = color(a[0])[0]
        elif action.startswith("align_"):
            s.HorizontalAlignment = {"align_left": -4131, "align_center": -4108,
                                     "align_right": -4152, "align_justify": -4130}[action]
        elif action == "insert_row": c.EntireRow.Insert()
        elif action == "insert_column": c.EntireColumn.Insert()
        elif action == "delete_row":
            if ui.confirm(f"حذف الصف {c.Row}؟"): c.EntireRow.Delete()
        elif action == "delete_column":
            if ui.confirm("حذف العمود الحالي؟"): c.EntireColumn.Delete()
        elif action == "delete":
            if ui.confirm("مسح محتوى الخلايا المحددة؟"): s.ClearContents()
        elif action == "merge": s.Merge()
        elif action == "autofit": c.CurrentRegion.Columns.AutoFit()
        elif action == "borders": s.Borders.LineStyle = 1
        elif action in ("sort_asc", "sort_desc"):
            r = c.CurrentRegion
            r.Sort(Key1=ws.Cells(r.Row, col(a[0])), Order1=1 if action == "sort_asc" else 2, Header=1)
        elif action == "chart":
            src = s if s.Cells.Count > 1 else c.CurrentRegion
            ws.ChartObjects().Add(300, 20, 420, 260).Chart.SetSourceData(src)
        elif action == "new_sheet": self.wb.Worksheets.Add()
        elif action == "page_break": ws.HPageBreaks.Add(c)
        elif action == "page_numbers": ws.PageSetup.CenterFooter = "&P"
        elif action == "landscape": ws.PageSetup.Orientation = 2
        elif action == "portrait": ws.PageSetup.Orientation = 1
        elif action == "picture":
            f = ui.pick_image()
            if f: ws.Shapes.AddPicture(f, False, True, c.Left, c.Top, -1, -1)
        elif action in ("img_bigger", "img_smaller"):
            i = self.image(); k = 1.2 if action == "img_bigger" else 0.8
            w, h = i.Width, i.Height
            i.LockAspectRatio = 0; i.Width = w * k; i.Height = h * k
        elif action == "img_rotate": self.image().IncrementRotation(90)
        elif action == "img_delete": self.image().Delete()
        elif action == "img_crop":
            i = self.image(); p = i.PictureFormat; dx, dy = i.Width * .05, i.Height * .05
            p.CropLeft += dx; p.CropRight += dx; p.CropTop += dy; p.CropBottom += dy
        elif action in ("img_brighter", "img_darker"):
            p = self.image().PictureFormat; k = .1 if action == "img_brighter" else -.1
            p.Brightness = min(1, max(0, p.Brightness + k))
        elif action == "img_gray": self.image().PictureFormat.ColorType = 2
        else: raise Failed("هذا الأمر خاص بـ Word")

class App:
    def __init__(self, root):
        self.root, self.target, self.stream, self.model = root, None, None, None
        self.chunks, self.results = [], queue.Queue()
        self.speller = Speller()
        self.english = tk.BooleanVar()
        self.accurate = tk.BooleanVar(value=True)
        self.review = tk.BooleanVar(value=True)
        root.protocol("WM_DELETE_WINDOW", lambda: (self.speller.close(), root.destroy()))
        root.title("المحرر الصوتي")
        root.geometry("420x520")
        root.attributes("-topmost", True)
        tk.Button(root, text="📂 افتح ملف Word أو Excel", command=self.open).pack(fill="x", padx=10, pady=6)
        self.mic = tk.Button(root, text="⏳ جاري تحميل النموذج", state="disabled",
                             font=("Segoe UI", 16), command=self.toggle)
        self.mic.pack(fill="x", padx=10)
        tk.Checkbutton(root, text="إملاء إنجليزي (كل الكلام يُكتب نصاً)",
                       variable=self.english).pack(pady=2)
        tk.Checkbutton(root, text="دقة أعلى (أبطأ شوية)", variable=self.accurate).pack()
        tk.Checkbutton(root, text="راجع النص قبل تنفيذه (ثم اضغط Enter)", variable=self.review).pack()
        self.entry = tk.Entry(root, justify="right", font=("Segoe UI", 12))
        self.entry.pack(fill="x", padx=10, pady=6)
        self.entry.bind("<Return>", lambda e: self.submit())
        self.log = tk.Text(root, font=("Segoe UI", 11), wrap="word")
        self.log.tag_configure("r", justify="right")
        self.log.pack(fill="both", expand=True, padx=10, pady=6)
        threading.Thread(target=self.load, daemon=True).start()
        self.poll()

    def say(self, text):
        self.log.insert("end", text + "\n", "r"); self.log.see("end")

    def confirm(self, q):
        return messagebox.askyesno("تأكيد", q, parent=self.root)

    def pick_image(self):
        f = filedialog.askopenfilename(filetypes=[("صور", "*.png *.jpg *.jpeg *.bmp *.gif")])
        return os.path.normpath(f) if f else None

    def ask_word(self, wrong, suggestions):
        return simpledialog.askstring("تدقيق إملائي",
            f"كلمة مشكوك فيها: {wrong}\nالاقتراحات: {'، '.join(suggestions) or 'لا يوجد'}\n"
            "عدّل الكلمة، أو اضغط Cancel لتركها كما هي.",
            initialvalue=suggestions[0] if suggestions else wrong, parent=self.root)

    def checked(self, text, english=False):
        try:
            return self.speller.fix(text, 1033 if english else 1025, self)
        except Exception as e:
            self.say(f"تعذر التدقيق الإملائي: {e}")
            return text

    def load(self):
        try:
            m = WhisperModel(os.path.join(BASE, "model"), device="cpu", compute_type="int8")
            self.results.put(("ready", m))
        except Exception as e:
            self.results.put(("error", f"تعذر تحميل النموذج: {e}"))

    def open(self):
        path = filedialog.askopenfilename(filetypes=[
            ("Office", "*.docx *.docm *.doc *.rtf *.xlsx *.xlsm *.xls *.csv")])
        if not path:
            return
        path = os.path.normpath(path)
        try:
            os.makedirs(BACKUPS, exist_ok=True)
            copy = os.path.join(BACKUPS, time.strftime("%Y%m%d-%H%M%S_") + os.path.basename(path))
            shutil.copy2(path, copy)
            is_word = path.lower().endswith((".docx", ".docm", ".doc", ".rtf"))
            self.target = (Word if is_word else Excel)(path)
            self.say("تم الفتح. نسخة احتياطية: " + copy)
        except Exception as e:
            self.say(f"تعذر فتح الملف: {e}")

    def toggle(self):
        try:
            if self.stream is None:
                self.chunks = []
                self.stream = sd.InputStream(samplerate=RATE, channels=1, dtype="float32",
                    callback=lambda d, *_: self.chunks.append(d.copy()))
                self.stream.start()
                self.mic.config(text="⏹ أوقف ونفذ", bg="#f88")
            else:
                self.stream.stop(); self.stream.close(); self.stream = None
                self.mic.config(text="⏳ جاري الفهم", state="disabled", bg="SystemButtonFace")
                if self.chunks:
                    audio = np.concatenate(self.chunks)[:, 0]
                    threading.Thread(target=self.transcribe, args=(audio, self.english.get(), self.accurate.get()), daemon=True).start()
                else:
                    self.results.put(("text", ""))
        except Exception as e:
            self.stream = None
            self.say(f"مشكلة في المايكروفون: {e}")

    def transcribe(self, audio, english, accurate):
        try:
            start = time.time()
            segments, _ = self.model.transcribe(audio, language="en" if english else "ar",
                                                initial_prompt=None if english else HINT,
                                                vad_filter=True, beam_size=5 if accurate else 1, temperature=0.0,
                                                without_timestamps=True, condition_on_previous_text=False)
            self.results.put(("time", f"زمن الفهم: {time.time() - start:.0f} ثانية"))
            self.results.put(("english" if english else "text", " ".join(s.text for s in segments).strip()))
        except Exception as e:
            self.results.put(("error", f"خطأ في فهم الصوت: {e}"))

    def poll(self):
        while not self.results.empty():
            kind, value = self.results.get()
            if kind == "ready":
                self.model = value
            elif kind == "time":
                self.say(value)
                continue
            elif kind == "error":
                self.say(value)
            elif kind in ("text", "english") and value and self.review.get():
                self.entry.delete(0, "end")
                self.entry.insert(0, value)
                self.entry.focus_force()
                self.say("راجع النص في الخانة وصححه، ثم اضغط Enter")
            elif kind == "english":
                self.write_english(value)
            else:
                self.execute(value)
            if self.model:
                self.mic.config(text="🎤 اضغط وتكلم", state="normal")
        self.root.after(100, self.poll)

    def submit(self):
        text = self.entry.get()
        self.entry.delete(0, "end")
        if self.english.get():
            self.write_english(text)
        else:
            self.execute(text)

    def write_english(self, text):
        if not text or not self.target:
            return self.say("لم أسمع شيئاً" if not text else "افتح ملفاً أولاً")
        try:
            self.target.run("write", [self.checked(text, english=True)], self)
            self.say("✔ " + text)
        except Exception as e:
            self.say(f"فشلت الكتابة: {e}")

    def execute(self, text):
        if not text.strip():
            return self.say("لم أسمع شيئاً")
        if not self.target:
            return self.say("افتح ملفاً أولاً")
        for part, result in parse(text):
            if result is None:
                self.say("لم أفهم: " + part)
                break
            try:
                action, args = result
                if action in ("write", "replace"):
                    args[-1] = self.checked(args[-1], english=args[-1].isascii())
                self.target.run(action, args, self)
                self.say("✔ " + part)
            except Failed as e:
                self.say(str(e)); break
            except Exception as e:
                self.say(f"فشل الأمر: {part} ({e})"); break

if __name__ == "__main__":
    pythoncom.CoInitialize()
    root = tk.Tk()
    App(root)
    root.mainloop()
