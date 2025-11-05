import win32com.client as win32
import shutil
import os

# === CONFIGURATION ===
FOLDER = r"C:\Users\seans\Desktop\#SeanGetAJobChallenge\Resumes"
FILENAME_PREFIX = "Sherrill, Sean_Resume_"
EXTENSION = ".docx"
TEMPLATE_PATH = os.path.join(FOLDER, FILENAME_PREFIX + "TEMPLATE" + EXTENSION)
MARGIN_STEP = 0.25 * 72 # 0.25 inch in Word points


class ResumeBuilder:

    def __init__(self, os):
        self.word = None
        self.doc = None
        self.current_file = None
        self.oversight = os

    def build(self):

        # BUILD NEW TEMPLATE
        name = input("Name?: ").strip()
        new_filename = FILENAME_PREFIX + name + EXTENSION
        new_file_path = os.path.join(FOLDER, new_filename)

        if os.path.exists(new_file_path):
            print(f"[WARN] A file named {new_filename} already exists.")
            choice = input("Type REPLACE to overwrite or CANCEL to abort: ").strip().upper()
            if choice == "CANCEL":
                print("[INFO] NEW operation cancelled.")
                return
            elif choice != "REPLACE":
                print("[ERROR] Invalid choice. NEW operation cancelled.")
                return

        shutil.copy(TEMPLATE_PATH, new_file_path)
        self.current_file = new_file_path
        self.word = win32.Dispatch("Word.Application")
        self.word.Visible = oversight
        self.doc = self.word.Documents.Open(new_file_path)


        ### SET RESUME DATA

        resume_data = input("Paste resume data: ").strip()
        resume_section_list = [section.strip() for section in resume_data.split("%") if section.strip()]

        if not len(resume_section_list) == 3:
            print(f"[ERROR] Invalid resume_data. Check number of percent signs in text.")
            return

        summary = resume_section_list[0]
        skills = resume_section_list[1]
        courses = resume_section_list[2]

        # Helper Function - Cursor Setter
        def move_cursor_to_placeholder(placeholder: str):
            selection = self.word.Selection
            find = selection.Find
            selection.HomeKey(Unit=6)  # 6 = wdStory (whole story start)
            count = 0
            ranges = []

            find.Text = placeholder
            find.Forward = True
            find.Wrap = 1

            while find.Execute():
                count += 1
                ranges.append(selection.Range.Duplicate)
                selection.Collapse(0)  # collapse to end to continue searching

            if not count == 1:
                if count == 0:
                    print(f"[ERROR] No placeholder found for {placeholder}")
                else:
                    print(f"[ERROR] More than one placeholder found for {placeholder}")
                return False
            else:
                rng = ranges[0]
                rng.Select()
                selection = self.word.Selection
                selection.Text = ""
                selection.Collapse(0)
                print(f"[INFO] Cursor positioned at {placeholder}")
                return True


        # SET SUMMARY DATA

        if not move_cursor_to_placeholder("[PROFESSIONAL_SUMMARY]") or not summary: return
        self.word.Selection.TypeText(summary)
        print(f"[INFO] Summary inserted")


        # SET SKILLS DATA

        if not move_cursor_to_placeholder("[SKILLS]") or not skills: return
        skill_list = [s.strip() for s in skills.split("|") if s.strip()]

        selection = self.word.Selection
        selection.Range.ListFormat.ApplyBulletDefault()
        for i, line in enumerate(skill_list):
            if ":" in line:
                before, after = line.split(":", 1)
                selection.Font.Bold = True
                selection.TypeText(before + ":")
                selection.Font.Bold = False
                selection.TypeText(" " + after.strip())
            else:
                selection.TypeText(line)

            if i < len(skill_list) - 1:
                selection.TypeParagraph()
        print(f"[INFO] Skills inserted: {len(skill_list)}")


        # SET COURSES DATA

        if not move_cursor_to_placeholder("[COURSES]") or not courses: return
        course_list = [c.strip() for c in courses.split("|") if c.strip()]

        selection = self.word.Selection
        for i, line in enumerate(course_list):
            if ":" in line:
                before, after = line.split(":", 1)
                selection.Font.Bold = True
                selection.TypeText(before + ":")
                selection.Font.Bold = False
                selection.TypeText(" " + after.strip())
            else:
                selection.TypeText(line)

            if i < len(course_list) - 1:
                selection.TypeParagraph()
        print(f"[INFO] Courses inserted: {len(course_list)}")


        ### FORMAT PAGE     (try w -> t -> wt -> wtt -> wwt -> wwtt -> wwwtt      So: w? -> thinner; t? -> wider; wt? -> taller; wtt? -> shorter, wider; wwt? -> taller; wwtt? -> wider; wwwtt? -> ;)

        ps = self.doc.PageSetup

        # Helper Functions - Margin Adjusters
        def thinner():
            ps.LeftMargin += MARGIN_STEP
            ps.RightMargin += MARGIN_STEP
        def wider():
            ps.LeftMargin = max(0, ps.LeftMargin - MARGIN_STEP)
            ps.RightMargin = max(0, ps.RightMargin - MARGIN_STEP)
        def shorter():
            ps.TopMargin += MARGIN_STEP
            ps.BottomMargin += MARGIN_STEP
        def taller():
            ps.TopMargin = max(0, ps.TopMargin - MARGIN_STEP)
            ps.BottomMargin = max(0, ps.BottomMargin - MARGIN_STEP)


        if self.doc.ComputeStatistics(2) > 1:  #(value is true if doc contains more than one page)

            # Fidget with margins
            attempts_left = 8
            while attempts_left > 0:
                if not self.doc.Range(self.doc.GoTo(What=1, Which=2).Start, self.doc.Content.End).Text.strip():
                    print(f"[INFO] Margins formatted. Attempts took: {8 - attempts_left}")
                    attempts_left = 0
                else:
                    attempts_left -= 1
                    if attempts_left == 7:
                        wider()
                    elif attempts_left == 6:
                        thinner()
                        taller()
                    elif attempts_left == 5:
                        wider()
                    elif attempts_left == 4:
                        taller()
                    elif attempts_left == 3:
                        shorter()
                        wider()
                    elif attempts_left == 2:
                        taller()
                    elif attempts_left == 1:
                        wider()
                    elif attempts_left == 0:
                        print("[ERROR] Document contains too much text to adjust using margins alone.")
                        return


            # Truncate to first page only
            try:
                rng = self.doc.GoTo(What=1, Which=2)  # 1 = wdGoToPage, 2 = wdGoToNext
                rng.End = self.doc.Content.End  # extend range to end of document
                rng.Delete()
                print("[INFO] Document truncated to first page only.")
            except Exception as e:
                print(f"[ERROR] Could not trim document: {e}")


            ### FINALIZE

            if self.oversight: input("Hit [ENTER] to finalize.")

            self.doc.Save()
            current_dir = os.path.dirname(self.current_file)
            pdf_dir = os.path.join(os.path.dirname(current_dir), "Resume_PDFs")
            os.makedirs(pdf_dir, exist_ok=True)  # ensure the folder exists
            base_name = os.path.splitext(os.path.basename(self.current_file))[0]
            pdf_path = os.path.join(pdf_dir, base_name + ".pdf")
            try:
                self.doc.SaveAs(pdf_path, FileFormat=17) # 17 = wdFormatPDF
                print(f"[INFO] PDF saved: {pdf_path}")
            except Exception as e:
                print(f"[ERROR] Could not save as PDF: {e}")

            if self.doc:
                try:
                    self.doc.Close(SaveChanges=False)
                except Exception:
                    pass
            if self.word:
                try:
                    self.word.Quit()
                except Exception:
                    pass
            print("[INFO] Word and document closed.")
            print("[INFO] Document finalized.")



if __name__ == "__main__":

    # SETUP
    print("Resume Builder CLI")
    oversight = True if input("Oversight? [Y/N]: ").upper() == "Y" else False

    # LOOP
    running = True
    while running:
        cmd = input(">>").strip().upper()

        if cmd == "START":
            builder = ResumeBuilder(oversight)
            builder.build()
        elif cmd == "QUIT":
            running = False
        else:
            print("[ERROR] Invalid command.")



