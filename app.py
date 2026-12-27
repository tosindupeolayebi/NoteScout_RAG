"""Ask My Notes in a small pop-up window. Run with: python app.py"""
print("Tosin's LLM is loading and getting ready to answer questions...", flush=True)

import tkinter as tk
from tkinter import filedialog
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

import ollama
from sentence_transformers import SentenceTransformer

LLM = "llama3.2:1b"  # smaller and faster
TOP_K = 2
MIN_SCORE = 0.3  # chunks scoring below this are treated as irrelevant
NOT_FOUND = "I couldn't find that in your notes."

# ---------- RAG ----------
embedder = SentenceTransformer("all-MiniLM-L6-v2")
chunks, chunk_vectors = [], None  # filled when you upload a file


def read_doc(path):
    """Old .doc files can only be read through Microsoft Word itself."""
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    word = win32com.client.DispatchEx("Word.Application")
    try:
        document = word.Documents.Open(str(path.resolve()), ReadOnly=True)
        content = document.Content.Text
        document.Close(False)
        return content
    finally:
        word.Quit()


def shape_text(shapes):
    """Collect text from slide shapes, including tables and grouped shapes."""
    lines = []
    for shape in shapes:
        if shape.has_text_frame:
            lines.append(shape.text_frame.text)
        elif getattr(shape, "has_table", False) and shape.has_table:
            lines += [" | ".join(c.text for c in row.cells) for row in shape.table.rows]
        elif hasattr(shape, "shapes"):
            lines += shape_text(shape.shapes)
    return lines


def read_ppt(path):
    """Old .ppt files can only be read through Microsoft PowerPoint itself."""
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    powerpoint = win32com.client.DispatchEx("PowerPoint.Application")
    deck = powerpoint.Presentations.Open(str(path.resolve()), True, False, False)
    try:
        return "\n".join(shape.TextFrame.TextRange.Text
                         for slide in deck.Slides
                         for shape in slide.Shapes if shape.HasTextFrame)
    finally:
        deck.Close()
        if powerpoint.Presentations.Count == 0:  # don't close your other slides
            powerpoint.Quit()


def read_file(path):
    kind = path.suffix.lower()
    if kind == ".txt":
        try:
            return path.read_text(encoding="utf-8-sig")
        except UnicodeDecodeError:
            return path.read_text(encoding="cp1252", errors="replace")
    if kind == ".pdf":
        import pdfplumber
        with pdfplumber.open(path) as pdf:
            return "\n".join(page.extract_text() or "" for page in pdf.pages)
    if kind == ".docx":
        import docx
        document = docx.Document(str(path))
        lines = [p.text for p in document.paragraphs]
        for table in document.tables:
            lines += [" | ".join(c.text for c in row.cells) for row in table.rows]
        return "\n".join(lines)
    if kind == ".doc":
        return read_doc(path)
    if kind == ".pptx":
        import pptx
        deck = pptx.Presentation(str(path))
        return "\n".join(line for slide in deck.slides for line in shape_text(slide.shapes))
    if kind == ".ppt":
        return read_ppt(path)
    raise ValueError("Please choose a .txt, .pdf, .doc, .docx, .ppt or .pptx file.")


def load_file(path):
    """Replace the current notes with the uploaded file."""
    global chunks, chunk_vectors
    words = read_file(path).split()
    if not words:
        raise ValueError("I found no text in that file. It may be a scan or a picture.")
    # pieces of 120 words, overlapping by 20 so ideas aren't cut in half
    new_chunks = [" ".join(words[i:i + 120]) for i in range(0, len(words), 100)]
    chunk_vectors = embedder.encode(new_chunks, normalize_embeddings=True)
    chunks = new_chunks


def answer(question, partial):
    if not chunks:
        return "Upload a file first using the + button."
    q = embedder.encode(question, normalize_embeddings=True)
    scores = chunk_vectors @ q
    best = scores.argsort()[::-1][:TOP_K]
    relevant = [chunks[i] for i in best if scores[i] >= MIN_SCORE]
    if not relevant:
        return NOT_FOUND

    context = "\n\n".join(relevant)
    prompt = (
        "Answer the question using only the notes below. "
        "Include only what directly answers it, in 1 to 3 sentences. "
        "Ignore anything in the notes that is not about the question. "
        f"If the notes don't answer it, reply exactly: {NOT_FOUND}\n\n"
        f"Notes:\n{context}\n\nQuestion: {question}"
    )
    stream = ollama.chat(
        model=LLM,
        messages=[{"role": "user", "content": prompt}],
        options={"temperature": 0, "num_predict": 150},  # keep answers short
        keep_alive="30m",  # keep the model loaded between questions
        stream=True,
    )
    for piece in stream:
        partial.append(piece["message"]["content"])
    return "".join(partial).strip()


# ---------- Window ----------
RED, HOVER, PRESSED, BUSY = "#820404", "#a31515", "#4f0202", "#b98a8a"
BG, BUBBLE, GREY = "#fffbfa", "#f4e8e8", "#6b6b6b"
FONT = "Georgia"
HINT = "Question goes here"

root = tk.Tk()
root.title("NoteScout")
screen_w, screen_h = root.winfo_screenwidth(), root.winfo_screenheight()
W, H = 530, min(600, screen_h - 120)
root.geometry(f"{W}x{H}+{(screen_w - W) // 2}+{(screen_h - H) // 2}")
root.minsize(420, 450)                          # smallest size allowed
root.maxsize(660, max(H, min(700, screen_h - 90)))  # largest size allowed
root.configure(bg=BG)

bottom = tk.Canvas(root, height=120, bg=BG, highlightthickness=0)
bottom.pack(side="bottom", fill="x")
chat = tk.Canvas(root, bg=BG, highlightthickness=0, yscrollincrement=20)
bar = tk.Scrollbar(root, orient="vertical", command=chat.yview)
bar.pack(side="right", fill="y")
chat.config(yscrollcommand=bar.set)
chat.pack(side="left", fill="both", expand=True)

messages = []  # each one is [who, text], so old questions stay on screen
worker = ThreadPoolExecutor(max_workers=1)
busy = False
attached = None  # (file, details) waiting to be sent with your next question


def rounded(canvas, x1, y1, x2, y2, r, **style):
    points = [x1+r, y1, x2-r, y1, x2, y1, x2, y1+r, x2, y2-r, x2, y2,
              x2-r, y2, x1+r, y2, x1, y2, x1, y2-r, x1, y1+r, x1, y1]
    return canvas.create_polygon(points, smooth=True, **style)


def draw_chat(event=None):
    chat.delete("all")
    w, h = chat.winfo_width(), chat.winfo_height()

    if not messages:  # welcome screen
        chat.create_text(w/2, 24, text="hello there!", font=(FONT, -15), fill=GREY)
        iy = h * 0.43
        chat.create_rectangle(w/2-13, iy-10, w/2+13, iy+9, outline=RED, width=4)
        chat.create_line(w/2-20, iy+14, w/2+20, iy+14, fill=RED, width=5, capstyle="round")
        chat.create_text(w/2, h * 0.59, text="Ask your question", font=(FONT, -40), fill="black")
        chat.create_text(w/2, h * 0.59 + 42, text="Upload your file and ask away!", font=(FONT, -15), fill=GREY)
        chat.config(scrollregion=(0, 0, w, h))
        return

    y = 20
    for who, message in messages:
        if who == "file":  # the uploaded file, on the right
            card(chat, w-270, y, *message)
            y += 70
        elif who == "you":  # boxed, on the right
            item = chat.create_text(w-44, y+12, text=message, anchor="ne",
                                    width=w*0.65, font=(FONT, -16))
            x1, y1, x2, y2 = chat.bbox(item)
            rounded(chat, x1-14, y1-12, x2+14, y2+12, 16, fill=BUBBLE, outline=BUBBLE)
            chat.tag_raise(item)
            y = y2 + 32
        else:  # answer, on the left
            colour = GREY if message == "Thinking…" else "#1f1f1f"
            item = chat.create_text(30, y, text=message, anchor="nw",
                                    width=w*0.75, font=(FONT, -16), fill=colour)
            y = chat.bbox(item)[3] + 26
    chat.config(scrollregion=(0, 0, w, max(y, h)))
    chat.yview_moveto(1.0)  # jump to the newest message


def details(path):
    if path.suffix.lower() == ".pdf":
        try:
            import pdfplumber
            with pdfplumber.open(path) as pdf:
                count = len(pdf.pages)
            return f"{count} page" + ("" if count == 1 else "s")
        except Exception:
            pass  # the real error is shown when the file is sent
    return f"{path.suffix[1:].upper()} document"


def card(canvas, x, y, path, info, tags=()):
    """A file card: little page icon, file name and details."""
    rounded(canvas, x, y, x+240, y+56, 12, fill=BUBBLE, outline=BUBBLE, tags=tags)
    canvas.create_rectangle(x+10, y+8, x+42, y+48, fill="white", outline="#cccccc", tags=tags)
    for line in range(y+16, y+44, 6):
        canvas.create_line(x+15, line, x+37, line, fill="#bbbbbb", tags=tags)
    name = path.stem
    if len(name) > 22:
        name = name[:13] + "..." + name[-6:]
    canvas.create_text(x+52, y+19, text=name, anchor="w", font=(FONT, -13), fill="#1f1f1f", tags=tags)
    canvas.create_text(x+52, y+39, text=info, anchor="w", font=(FONT, -12), fill=GREY, tags=tags)


def extra():
    return 68 if attached else 0


def draw_bottom(event=None):
    w, e = bottom.winfo_width(), extra()
    bottom.delete("all")
    bottom.config(height=124 + e)
    rounded(bottom, 28, 14, w-28, 74+e, 18, fill=BG, outline=RED, width=2)
    if attached:
        card(bottom, 44, 24, *attached)
        bottom.create_text(300, 34, text="×", font=("Segoe UI", -18), fill=RED, tags="remove")
    bottom.create_text(52, 42+e, text="+", font=("Segoe UI", -28), fill=RED, tags="plus")
    bottom.create_window(76, 44+e, window=entry, anchor="w", width=w-166, height=34)
    colour = BUSY if busy else RED
    rounded(bottom, w-82, 26+e, w-46, 62+e, 9, fill=colour, outline=colour, tags=("send", "shape"))
    bottom.create_text(w-64, 43+e, text="↑", font=("Segoe UI", -24, "bold"),
                       fill="white", tags=("send", "arrow"))
    bottom.create_text(w/2, 91+e, text="This LLM can make mistakes so cross-check important information.",
                       font=(FONT, -10), fill=GREY)


def paint(colour):
    bottom.itemconfig("shape", fill=colour, outline=colour)


def hover(event=None):
    if not busy:
        paint(HOVER)
        bottom.config(cursor="hand2")


def leave(event=None):
    paint(BUSY if busy else RED)
    bottom.config(cursor="")


def press(event=None):
    if not busy:
        paint(PRESSED)
        bottom.move("send", 0, 2)  # the button dips


def release(event):
    if busy:
        return
    bottom.move("send", 0, -2)
    paint(RED)
    w = bottom.winfo_width()
    if w-82 <= event.x <= w-46 and 26+extra() <= event.y <= 64+extra():
        ask()


def update_hint(*args):
    """Show the placeholder only while the input box is empty."""
    if typed.get():
        hint.place_forget()
    else:
        hint.place(x=4, rely=0.5, anchor="w")


def check(job, partial, shown=0):
    global busy
    if not job.done():
        if len(partial) > shown:  # new words have arrived
            shown = len(partial)
            messages[-1][1] = "".join(partial)
            draw_chat()
        root.after(100, check, job, partial, shown)
        return
    try:
        messages[-1][1] = job.result()
    except Exception as error:
        messages[-1][1] = f"Something went wrong.\n\n{error}"
    busy = False
    draw_chat()
    paint(RED)


def run(path, question, partial):
    if path:
        load_file(path)
    if not question:
        return "I've read your file. What would you like to ask?"
    return answer(question, partial) + "\n\nIf you have more questions, please ask below."


def upload(event=None):
    global attached
    if busy:
        return
    chosen = filedialog.askopenfilename(
        title="Choose your notes",
        filetypes=[("Notes", "*.txt *.pdf *.doc *.docx *.ppt *.pptx")])
    if chosen:
        path = Path(chosen)
        attached = (path, details(path))
        draw_bottom()
        entry.focus()


def remove_file(event=None):
    global attached
    attached = None
    draw_bottom()


def ask(event=None):
    global busy, attached
    question = entry.get().strip()
    if busy or not (question or attached):
        return
    entry.delete(0, "end")
    sent, attached = attached, None
    path = sent[0] if sent else None
    if sent:
        messages.append(["file", sent])
    if question:
        messages.append(["you", question])
    if not path and not chunks:
        messages.append(["llm", "Please upload a file with the + button, then ask your question again."])
        draw_chat()
        return
    busy = True
    messages.append(["llm", "Thinking…"])
    draw_bottom()
    draw_chat()
    partial = []
    check(worker.submit(run, path, question, partial), partial)


def scroll(event):
    top, end = chat.yview()
    if end - top < 1:
        chat.yview_scroll(-3 if event.delta > 0 else 3, "units")


def red_frame():
    """Colour the title bar and border red (Windows 11 only)."""
    try:
        from ctypes import byref, c_int, sizeof, windll
        root.update()
        window = windll.user32.GetParent(root.winfo_id())
        # Windows writes colours backwards: 0x00BBGGRR
        for part, colour in ((34, 0x040482), (35, 0x040482), (36, 0xFFFFFF)):
            windll.dwmapi.DwmSetWindowAttribute(window, part, byref(c_int(colour)), sizeof(c_int))
    except (ImportError, AttributeError, OSError):
        pass  # not Windows, so keep the normal frame


typed = tk.StringVar()
entry = tk.Entry(root, textvariable=typed, font=(FONT, -17), bg=BG, relief="flat",
                 highlightthickness=0, insertbackground=RED)
hint = tk.Label(entry, text=HINT, font=(FONT, -17), fg=GREY, bg=BG, bd=0, cursor="xterm")
hint.bind("<Button-1>", lambda event: entry.focus())
typed.trace_add("write", update_hint)
update_hint()
entry.bind("<Return>", ask)
bottom.tag_bind("plus", "<ButtonRelease-1>", upload)
bottom.tag_bind("remove", "<ButtonRelease-1>", remove_file)
bottom.tag_bind("plus", "<Enter>", lambda event: bottom.config(cursor="hand2"))
bottom.tag_bind("plus", "<Leave>", lambda event: bottom.config(cursor=""))
for name, action in (("<Enter>", hover), ("<Leave>", leave),
                     ("<ButtonPress-1>", press), ("<ButtonRelease-1>", release)):
    bottom.tag_bind("send", name, action)
chat.bind("<Configure>", draw_chat)    
bottom.bind("<Configure>", draw_bottom)
root.bind_all("<MouseWheel>", scroll)
root.bind("<Up>", lambda event: chat.yview_scroll(-3, "units"))
root.bind("<Down>", lambda event: chat.yview_scroll(3, "units"))
red_frame()
entry.focus()
worker.submit(ollama.generate, model=LLM, keep_alive="30m")  # load the model early
root.mainloop()
