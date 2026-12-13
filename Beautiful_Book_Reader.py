"""
Beautiful Book Reader v2
========================
PDF / TXT / DOCX reader with:
- Female voice
- Play / Pause / Stop
- Speed control
- Paragraph highlighting
- Beautiful dark UI
- Menu bar (File / Playback / Help)

"""

import os
import sys
import subprocess
import threading
import time
import tkinter as tk
from tkinter import filedialog, ttk, messagebox


# ==========================================================
# AUTO INSTALL DEPENDENCIES
# ==========================================================

REQUIRED = {
    "pyttsx3": "pyttsx3",
    "fitz": "PyMuPDF",
    "docx": "python-docx",
}


def install_packages():

    for module, package in REQUIRED.items():

        try:
            __import__(module)

        except ImportError:

            print("Installing:", package)

            subprocess.run(
                [
                    sys.executable,
                    "-m",
                    "pip",
                    "install",
                    package,
                    "--quiet"
                ]
            )


install_packages()


# ==========================================================
# IMPORTS AFTER INSTALL
# ==========================================================

import pyttsx3
import fitz

from docx import Document


# ==========================================================
# FILE READING
# ==========================================================

def extract_pdf(path):

    try:

        doc = fitz.open(path)

        text = ""

        empty_pages = []

        for page_num, page in enumerate(doc):

            page_text = page.get_text()

            if not page_text.strip():
                empty_pages.append(page_num + 1)

            text += page_text + "\n"

        page_count = doc.page_count

        doc.close()

        if not text.strip():
            return None, "PDF contains scanned images only."

        if empty_pages:

            print(
                f"WARNING: {len(empty_pages)} of {page_count} pages had "
                f"no extractable text (likely scanned images, no OCR): "
                f"pages {empty_pages}"
            )

        return text.strip(), None


    except Exception as e:

        return None, str(e)



def extract_txt(path):

    try:

        with open(
            path,
            "r",
            encoding="utf-8",
            errors="ignore"
        ) as f:

            return f.read(), None


    except Exception as e:

        return None, str(e)



def extract_docx(path):

    try:

        doc = Document(path)

        text = []

        for p in doc.paragraphs:

            if p.text.strip():
                text.append(p.text.strip())


        return "\n\n".join(text), None


    except Exception as e:

        return None, str(e)



def split_text(text):

    import re

    parts = re.split(
        r"\n\s*\n",
        text
    )


    result=[]


    for p in parts:

        p=p.strip()

        if len(p)<5:
            continue


        if len(p)>700:

            sentences=re.split(
                r"(?<=[.!?])\s+",
                p
            )

            current=""

            for s in sentences:

                if len(current)+len(s)<600:

                    current += " "+s

                else:

                    result.append(
                        current.strip()
                    )

                    current=s


            if current:
                result.append(current.strip())

        else:

            result.append(p)



    return result



# ==========================================================
# VOICE
# ==========================================================

def find_female_voice(engine):

    voices=engine.getProperty("voices")

    if not voices:

        print(
            "WARNING: pyttsx3 found ZERO installed voices on this "
            "system. No audio will play until a TTS voice is "
            "installed. On Windows this means SAPI5 has no voices "
            "registered; on Linux, install 'espeak' or 'espeak-ng' "
            "(e.g. sudo apt install espeak); on macOS this should "
            "not normally happen."
        )

    else:

        print(f"Found {len(voices)} TTS voice(s): "
              f"{[v.name for v in voices]}")


    preferred=[
        "zira",
        "hazel",
        "samantha",
        "female",
        "woman"
    ]


    for v in voices:

        name=v.name.lower()

        for p in preferred:

            if p in name:
                return v.id


    if len(voices)>1:

        return voices[1].id


    if voices:

        return voices[0].id


    return None



# ==========================================================
# MAIN APP
# ==========================================================

class BookReader:


    def __init__(self,root):

        self.root=root

        self.root.title(
            "📖 Beautiful Book Reader"
        )

        self.root.geometry(
            "950x950"
        )

        self.root.configure(
            bg="#17120C"
        )


        self.paragraphs=[]

        self.paragraph_spans=[]

        self.index=0

        self.running=False

        self.paused=False

        self.thread=None

        self.current_path=None


        # IMPORTANT: no pyttsx3 engine is created or kept on the main
        # thread. On Windows, pyttsx3's SAPI5 driver uses COM, which
        # is bound to the OS thread that created it - using an engine
        # from a different thread than the one that created it causes
        # calls to silently fail (reads a word, then "finishes" the
        # rest instantly with no audio). The engine is created fresh
        # INSIDE the background playback thread instead (see
        # read_loop). The main thread only stores plain values below,
        # which the worker thread applies to its own engine instance.

        self.rate=150

        self.volume=1


        _tmp_engine=pyttsx3.init()

        self.voice_id=find_female_voice(_tmp_engine)

        del _tmp_engine


        self.create_menu()
        self.create_ui()
        self.create_controls()
        self.create_status_bar()
        self.create_reader_area()
        print("CONTROL PANEL CREATED")

    # ======================================================
    # MENU BAR
    # ======================================================

    def create_menu(self):

        menubar = tk.Menu(self.root)

        # ---------------- File menu ----------------
        file_menu = tk.Menu(menubar, tearoff=0)

        file_menu.add_command(
            label="Open Book...",
            accelerator="Ctrl+O",
            command=self.open_book
        )

        file_menu.add_command(
            label="Close Book",
            accelerator="Ctrl+W",
            command=self.close_book
        )

        file_menu.add_separator()

        file_menu.add_command(
            label="Exit",
            accelerator="Ctrl+Q",
            command=self.close_app
        )

        menubar.add_cascade(label="File", menu=file_menu)

        # ---------------- Playback menu ----------------
        play_menu = tk.Menu(menubar, tearoff=0)

        play_menu.add_command(
            label="Play / Pause",
            accelerator="Space",
            command=self.toggle_play_pause
        )

        play_menu.add_separator()

        play_menu.add_command(
            label="Speed Up",
            accelerator="Ctrl+Up",
            command=lambda: self.adjust_speed(20)
        )

        play_menu.add_command(
            label="Slow Down",
            accelerator="Ctrl+Down",
            command=lambda: self.adjust_speed(-20)
        )

        menubar.add_cascade(label="Playback", menu=play_menu)

        # ---------------- Help menu ----------------
        help_menu = tk.Menu(menubar, tearoff=0)

        help_menu.add_command(
            label="Keyboard Shortcuts",
            command=self.show_shortcuts
        )

        help_menu.add_command(
            label="About",
            command=self.show_about
        )

        menubar.add_cascade(label="Help", menu=help_menu)

        self.root.config(menu=menubar)


    def show_shortcuts(self):

        messagebox.showinfo(
            "Keyboard Shortcuts",
            "Ctrl+O    Open book\n"
            "Ctrl+W    Close book\n"
            "Ctrl+Q    Exit\n"
            "Space     Play / Pause\n"
            "Ctrl+Up   Speed up\n"
            "Ctrl+Down Slow down\n\n"
            "Click any paragraph in the text to jump\n"
            "the reading position there."
        )


    def show_about(self):

        messagebox.showinfo(
            "About",
            "📖 Beautiful Book Reader\n\n"
            "Reads PDF, TXT and DOCX files aloud\n"
            "with paragraph highlighting and\n"
            "adjustable playback speed."
        )


    # ======================================================
    # UI
    # ======================================================

    def create_ui(self):

        # NOTE: this only builds the fixed-size header at the top.
        # create_controls() and create_status_bar() also pack fixed
        # widgets. create_reader_area() must run LAST (see __init__)
        # so its text box is the one that expands into the leftover
        # space, instead of getting squeezed to a tiny fixed height.

        title=tk.Label(
            self.root,
            text="📖 Beautiful Book Reader",
            font=("Georgia",24,"bold"),
            bg="#17120C",
            fg="#D8AA55"
        )

        title.pack(
            pady=(20,0)
        )


        self.book_label=tk.Label(
            self.root,
            text="No book opened",
            font=("Georgia",14),
            bg="#17120C",
            fg="#BCA06A"
        )

        self.book_label.pack()


        self.count_label=tk.Label(
            self.root,
            text="",
            font=("Georgia",11),
            bg="#17120C",
            fg="#7A6540"
        )

        self.count_label.pack(pady=(0,10))


    # ======================================================
    # READER AREA (scrollable, shows the WHOLE book)
    # ======================================================

    def create_reader_area(self):

        frame=tk.Frame(
            self.root,
            bg="#241B10"
        )

        frame.pack(
            side="top",
            fill="both",
            expand=True,
            padx=30,
            pady=(0,10)
        )



        scroll=tk.Scrollbar(frame)

        scroll.pack(
            side="right",
            fill="y"
        )



        self.text=tk.Text(
            frame,
            wrap="word",
            font=("Georgia",16),
            bg="#241B10",
            fg="#E8D8A8",
            yscrollcommand=scroll.set,
            padx=25,
            pady=25
        )

        self.text.pack(
            fill="both",
            expand=True
        )


        scroll.config(
            command=self.text.yview
        )


        self.text.tag_configure(
            "current",
            background="#57401D",
            foreground="#FFD978"
        )

        self.text.config(state="disabled")

        # Click any paragraph to jump the reading position there -
        # press Play afterward to read from that spot onward.
        self.text.bind("<Button-1>", self.on_text_click)
        self.text.config(cursor="hand2")


    def on_text_click(self, event):

        if not self.paragraph_spans:
            return

        click_pos=self.text.index(f"@{event.x},{event.y}")

        for i, (start, end) in enumerate(self.paragraph_spans):

            if self.text.compare(click_pos, ">=", start) and \
               self.text.compare(click_pos, "<", end):

                was_playing=self.running

                if not was_playing:

                    self.stop()

                self.index=i

                self.show_paragraph()

                if was_playing:

                    self.status.config(
                        text=f"Jumping to section {i+1} of "
                             f"{len(self.paragraphs)}..."
                    )

                else:

                    self.status.config(
                        text=f"Selected section {i+1} of "
                             f"{len(self.paragraphs)} — press Play "
                             f"to read from here"
                    )

                break


    # ======================================================
    # STATUS BAR (progress + status text)
    # ======================================================

    def create_status_bar(self):

        self.status=tk.Label(
            self.root,
            text="Ready",
            bg="#17120C",
            fg="#9A8250"
        )

        self.status.pack(
            side="bottom",
            pady=5
        )


        self.progress=tk.DoubleVar()


        self.bar=ttk.Progressbar(
            self.root,
            variable=self.progress,
            maximum=100
        )

        self.bar.pack(
            side="bottom",
            fill="x",
            padx=40,
            pady=(0,5)
        )


    # ======================================================
    # CONTROL PANEL
    # ======================================================

    def create_controls(self):

        # NOTE: panel.pack() is deliberately called at the END of this
        # method (after the speed frame is packed) — with side="bottom"
        # packing, whichever widget is packed LAST ends up closest to
        # the reader area above it. We want: reader area / panel / speed
        # (speed at the very bottom of the window).
        panel=tk.Frame(
            self.root,
            bg="#17120C"
        )


        btn_style={
            "font":("Georgia",12),
            "bg":"#302313",
            "fg":"#E5B85C",
            "activebackground":"#57401D",
            "activeforeground":"white",
            "relief":"flat",
            "padx":15,
            "pady":8
        }



        tk.Button(
            panel,
            text="📂 Open Book",
            command=self.open_book,
            **btn_style
        ).grid(
            row=0,
            column=0,
            padx=5
        )


        self.play_btn=tk.Button(
            panel,
            text="▶ Play",
            command=self.toggle_play_pause,
            **btn_style
        )

        self.play_btn.grid(
            row=0,
            column=1,
            padx=5
        )



        speed=tk.Frame(
            self.root,
            bg="#17120C"
        )

        speed.pack(
            side="bottom",
            pady=5
        )


        tk.Label(
            speed,
            text="Speed",
            bg="#17120C",
            fg="#BCA06A",
            font=("Georgia",11)
        ).pack(
            side="left"
        )



        self.speed=tk.Scale(
            speed,
            from_=70,
            to=250,
            orient="horizontal",
            length=300,
            bg="#17120C",
            fg="#D8AA55",
            troughcolor="#3A2A15",
            highlightthickness=0,
            command=self.change_speed
        )


        self.speed.set(150)


        self.speed.pack(
            side="left",
            padx=15
        )


        tk.Button(
            speed,
            text="🐢 Slow",
            command=lambda:self.adjust_speed(-20),
            **btn_style
        ).pack(
            side="left",
            padx=5
        )


        tk.Button(
            speed,
            text="🐇 Fast",
            command=lambda:self.adjust_speed(20),
            **btn_style
        ).pack(
            side="left",
            padx=5
        )


        panel.pack(
            side="bottom",
            pady=15
        )


    # ======================================================
    # OPEN BOOK
    # ======================================================

    def open_book(self):

        path=filedialog.askopenfilename(
            title="Open Book",
            filetypes=[
                (
                    "Books",
                    "*.pdf *.txt *.docx"
                )
            ]
        )


        if not path:
            return



        self.stop()


        ext=os.path.splitext(path)[1].lower()



        if ext==".pdf":

            text,error=extract_pdf(path)


        elif ext==".docx":

            text,error=extract_docx(path)


        else:

            text,error=extract_txt(path)



        if error:

            messagebox.showerror(
                "Error",
                error
            )

            return



        self.paragraphs=split_text(text)

        self.index=0

        self.current_path=path



        self.book_label.config(
            text="📖 "+os.path.basename(path)
        )


        self.render_full_text()

        self.show_paragraph()

        self.status.config(
            text=f"Loaded {len(self.paragraphs)} sections"
        )


    # ======================================================
    # CLOSE BOOK (menu action)
    # ======================================================

    def close_book(self):

        self.stop()

        self.paragraphs=[]

        self.paragraph_spans=[]

        self.index=0

        self.current_path=None

        self.book_label.config(
            text="No book opened"
        )

        self.count_label.config(text="")

        self.text.config(state="normal")
        self.text.delete("1.0","end")
        self.text.config(state="disabled")

        self.progress.set(0)

        self.status.config(text="Book closed")



    # ======================================================
    # RENDER THE WHOLE BOOK (called once per open_book)
    # ======================================================

    def render_full_text(self):

        # Inserts every paragraph into the text widget ONE time and
        # records the (start, end) index of each one, so navigating
        # or playing just moves a highlight instead of re-drawing
        # the whole document every step. This is also what lets you
        # scroll through and see the entire book, not just a small
        # window around the current spot.

        self.paragraph_spans=[]

        self.text.config(state="normal")

        self.text.delete("1.0","end")


        for paragraph in self.paragraphs:

            start=self.text.index("end-1c")

            self.text.insert("end", paragraph)

            end=self.text.index("end-1c")

            self.paragraph_spans.append((start, end))

            self.text.insert("end", "\n\n")


        self.text.config(state="disabled")


    # ======================================================
    # DISPLAY / HIGHLIGHT CURRENT PARAGRAPH
    # ======================================================

    def show_paragraph(self):

        if not self.paragraphs:
            return


        self.text.tag_remove("current", "1.0", "end")


        if 0 <= self.index < len(self.paragraph_spans):

            start, end = self.paragraph_spans[self.index]

            self.text.tag_add("current", start, end)

            self.text.see(start)


        total=len(self.paragraphs)

        self.count_label.config(
            text=f"Section {self.index+1} of {total}"
        )


        if total>1:

            value=(
                self.index /
                (total-1)
            )*100

            self.progress.set(
                value
            )

        else:

            self.progress.set(100 if total else 0)


    # ======================================================
    # TEXT TO SPEECH
    # ======================================================

    def toggle_play_pause(self):

        if not self.paragraphs:

            self.status.config(text="Open a book first")

            return


        if self.running and not self.paused:

            # currently playing -> pause it
            self.paused=True

            self.status.config(text="Pausing...")

            self.play_btn.config(text="▶ Play")

            return


        if self.running and self.paused:

            # paused -> resume
            self.paused=False

            self.status.config(text="Resumed")

            self.play_btn.config(text="⏸ Pause")

            return


        # nothing running -> start fresh
        self.play_btn.config(text="⏸ Pause")

        self.play()



    def play(self):

        if not self.paragraphs:

            self.status.config(
                text="Open a book first"
            )

            return


        if self.running and self.paused:

            # resume from pause
            self.paused=False

            self.status.config(text="Resumed")

            return


        if self.running:
            # already playing
            return


        self.running=True

        self.paused=False



        self.thread=threading.Thread(
            target=self.read_loop,
            daemon=True
        )

        self.thread.start()



    def read_loop(self):

        # A fresh pyttsx3 engine is created for EVERY paragraph here.
        # This looks wasteful, but it's the documented workaround for
        # a well-known pyttsx3 issue: calling say()+runAndWait()
        # repeatedly on the SAME engine instance only reliably speaks
        # the first time - every call after that returns almost
        # instantly without actually producing audio. That produces
        # exactly the symptom of "reads the first sentence, then
        # races through the rest silently."
        #
        # This all still happens inside this one background thread
        # (never touched by the GUI thread) to avoid the separate
        # cross-thread COM issue on Windows.

        def new_engine():

            e=pyttsx3.init()

            if self.voice_id:

                e.setProperty("voice", self.voice_id)

            e.setProperty("rate", self.rate)

            e.setProperty("volume", self.volume)

            return e


        try:

            while self.running:


                if self.paused:

                    time.sleep(0.2)

                    continue



                if self.index>=len(self.paragraphs):

                    self.running=False

                    self.root.after(
                        0,
                        lambda: self.status.config(text="Finished reading")
                    )

                    self.root.after(
                        0,
                        lambda: self.play_btn.config(text="▶ Play")
                    )

                    break



                current=self.paragraphs[self.index]

                i=self.index

                n=len(self.paragraphs)


                self.root.after(0, self.show_paragraph)

                self.root.after(
                    0,
                    lambda i=i, n=n: self.status.config(
                        text=f"🔊 Reading section {i+1} of {n}"
                    )
                )


                try:

                    engine=new_engine()

                    print(f"Speaking section {i+1}/{n} "
                          f"({len(current)} chars)...", flush=True)

                    engine.say(current)

                    engine.runAndWait()

                    engine.stop()

                    del engine

                    print(f"Finished section {i+1}/{n}", flush=True)

                    # Give the audio driver a moment to fully release
                    # before the next engine grabs it. Creating and
                    # destroying pyttsx3 engines back-to-back with no
                    # gap is what causes later paragraphs to fail
                    # silently while a single, unhurried call (e.g.
                    # clicking a paragraph, then pressing Play) works.
                    time.sleep(0.3)


                except Exception as e:

                    print(f"TTS error on paragraph {self.index}: {e}")

                    self.index+=1

                    continue


                # Only auto-advance to the next section if nothing
                # changed self.index while this one was being spoken.
                # If Next/Previous (or a click on a paragraph) moved
                # it in the meantime, honor that target instead of
                # silently overwriting it.
                if self.index==i:

                    self.index=i+1


            finished_normally = not self.running and self.index>=len(self.paragraphs)


        except Exception as e:

            print(f"read_loop crashed: {e}")

            self.running=False

            finished_normally = True


        if not finished_normally:

            self.root.after(
                0,
                lambda: self.status.config(text="Stopped")
            )

            self.root.after(
                0,
                lambda: self.play_btn.config(text="▶ Play")
            )



    def stop(self):

        was_running=self.running

        self.running=False

        self.paused=False

        if was_running:

            # the background thread will flip this to "Stopped" once
            # it actually exits (it may be mid-sentence right now)
            self.status.config(text="Stopping...")

        else:

            # nothing was playing, so there's no thread left to ever
            # update the status - set it directly
            self.status.config(text="Stopped")

        self.play_btn.config(text="▶ Play")



    # ======================================================
    # SPEED
    # ======================================================

    def change_speed(self,value):

        # Just stores the value - the background playback thread
        # (read_loop) picks this up before speaking each section.
        self.rate=int(value)



    def adjust_speed(self,value):

        new=max(
            70,
            min(
                250,
                self.rate+value
            )
        )


        self.rate=new


        self.speed.set(
            new
        )
    # ======================================================
    # KEYBOARD SHORTCUTS AND CLOSE HANDLING
    # ======================================================

    def setup_keys(self):

        self.root.bind(
            "<space>",
            lambda e: self.toggle_play_pause()
        )

        self.root.bind(
            "<Control-o>",
            lambda e: self.open_book()
        )

        self.root.bind(
            "<Control-w>",
            lambda e: self.close_book()
        )

        self.root.bind(
            "<Control-q>",
            lambda e: self.close_app()
        )

        self.root.bind(
            "<Control-Up>",
            lambda e: self.adjust_speed(20)
        )

        self.root.bind(
            "<Control-Down>",
            lambda e: self.adjust_speed(-20)
        )



    def close_app(self):

        self.stop()

        time.sleep(0.2)

        self.root.destroy()



# ==========================================================
# START APPLICATION
# ==========================================================

def main():

    root=tk.Tk()

    app=BookReader(root)

    app.setup_keys()

    root.protocol(
        "WM_DELETE_WINDOW",
        app.close_app
    )

    root.mainloop()



if __name__=="__main__":

    main()
