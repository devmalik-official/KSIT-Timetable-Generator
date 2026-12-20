# Timetable Generator (KSIT)

Fill three small Excel sheets, add your own rules inside the app, and get a clash-free timetable
(OR-Tools CP-SAT) for every class, teacher and room. No AI service or API key is needed.

## Run

    pip install -r requirements.txt
    uvicorn app:app --port 8000

Open http://localhost:8000. Everything the page needs (React, the PDF/PNG libraries, the font) is included in `static/vendor` and `static/fonts`, so it works without internet.

## The flow

1. **Upload** - download the template, fill it, drop it on the page.
2. **Check Data** - counts, any errors in your file (with sheet and row), and what the app worked out for you.
3. **Rules** - optional. Quick-start buttons, a rule builder made of dropdowns, and a teacher availability grid.
4. **Generate** - time limit, "each subject once a day", minimum periods per day, then generate.
5. **Timetable** - view by Class / Faculty / Room, click a session to highlight a subject, *Try another version*,
   *Export to Excel*, *Save project* (reopen it later from step 1) or *Download* (PNG or PDF of the timetable sheet, or one PDF with every class).
   The sheet follows the KSIT master timetable layout. Fill in the *Timetable details* box under it (department, year, W.E.F, class teacher, subject codes) and it appears on the sheet and in the download.

## The Excel template (3 sheets)

**Setup** - working days (Yes/No), period start/end times, rooms (name, Classroom/Lab, capacity optional),
and two settings: *Lab batches per class* (default 2) and *Minimum periods per day* (default 4, 0 = none).

**Teachers** - name, optional *Max periods a day*, optional *Availability* such as
`Mon-Fri 09:30-12:45` or `Mon,Wed 09:00-13:00; Fri 09:00-11:00` (empty = free all day).

**Courses** - one row per subject, and several teacher columns for every section (the section header is merged across them).
- Row 1: section names (5A, 5B ...). Row 2: students (empty = 60). Row 3: home classroom (optional). **Row 4: class teacher** (optional, picked from a dropdown; it appears on the timetable sheet automatically).
- From row 5: one subject per row. Column B is L-T-P, e.g. `3-0-2`; a plain `4` means 4 lecture periods. Optional columns: short name, *Block* (overrides the lab block size) and *Subject code* (BCS501), which fills the Subject Code column of the timetable.
- **Teachers are never typed.** Every teacher cell is a dropdown filled from the Teachers sheet (add a teacher there first and it shows up in the list). An empty section = that section does not have the subject.
  - Teachers teaching together (co-teachers): pick one in each column of the section.
  - Lab batches with different teachers: pick the first batch's teacher(s), then `--- next batch ---`, then the second batch's teacher(s).
- A subject with practical periods is a lab (blocks of 2 by default). `3-0-2` makes a theory part (3) and a lab part (2); both use the teachers picked in that section.

Older files (one cell per section, teacher names typed, teachers separated by `,` and `;`) still upload and work. To convert one to the new layout with dropdowns:

    python excel_tools.py my_old_file.xlsx          # writes my_old_file-new-format.xlsx

The app creates IDs, lab/theory types, batches, room options and home rooms itself, and lists these
choices on the Check Data step. The older detailed template (`Timetable_Input_Template_Detailed.xlsx`,
every ID and pinned room by hand) still works if you upload it.

## Rules (built in the app, no text parsing)

A rule is: **Must / Prefer** + *who* (teachers, classes, subjects, labs or theory) + one of
**must NOT be on** days/periods, **may ONLY be on** days/periods, or **at most N periods a day**.
By default, each lab's periods become one continuous block, so each batch has each lab once a week. Batches in the same
class have labs in parallel. Different subjects are preferred, but the same lab may run for both batches when teachers
and rooms allow it; a batch cannot be left free while another batch is in a lab. **Lab frequency** (Rules step, always a Must) can override the default number of separate sessions
for selected labs. With 1, all periods form one continuous block (for example, a 4-period lab is one block of 4).
Choose specific labs or leave it empty for all labs. The Excel file is not changed. If the requested lab blocks cannot fit,
the app reports unplaced periods rather than splitting labs or leaving another batch free.

The availability grid turns clicked cells into "not on" rules for one teacher. Rules are shown in words,
with how many sessions they affect, and are saved inside the project file.

## Files

- `app.py` - routes: upload/parse, generate, Excel export, templates
- `simple.py` - reads the 3-sheet template and fills in all the details
- `excel_tools.py` - builds the Courses sheet with dropdowns and converts older input files to it
- `core.py` - detailed-template parser, the solver, and an independent clash checker
- `rules.py` - rule validation and matching
- `static/index.html` - the whole frontend (React via CDN) plus the logo and campus images
- `Sample_Filled_Data.xlsx` - a ready example to try

## If "No timetable found" appears

The Generate step now finds any valid timetable first, then improves it. If none is found, press **Find out why**:
it tries each relaxation on its own (one more lab room, no daily minimum, subjects more than once a day,
no teacher availability, no "Must" rules) and tells you which one makes a timetable possible.
On upload, the Check Data step also warns when lab rooms are more than 70% full, the usual cause.

## Always get a complete, clash-free timetable

Generate never ends with "no timetable" and never leaves periods unplaced. It works in this order:

1. Your exact settings.
2. If they cannot all be met, your own wishes are relaxed one at a time (minimum periods per day, subject once a day, "Must" rules).
3. If the real rooms and teachers still cannot hold everything, a guaranteed last step places every remaining period:
   - **No free room:** the period goes into a virtual room called *Extra Lab N* or *Extra Room N* (as few as possible).
   - **Teacher busy or unavailable:** the period is placed and marked *SUBSTITUTE NEEDED*. It is left out of that teacher's own timetable, so no teacher is ever double-booked.
   - **No free block for a multi-period lab:** it is split into single periods.
   - A class is never in two places at once, and a room is never used twice.

The Timetable step then lists exactly what to add (for example "Add at least 2 more lab rooms") so you can switch to real resources and generate again.
An assignment with no suitable room (too few seats, wrong type) no longer stops the app; it gets a flagged virtual room.
The only input that cannot be solved is one that is impossible on paper, such as a class that needs more periods than the week has. Check Data reports that as an error with the sheet and row.

## Self-check and self-repair

Every timetable is checked by an independent verifier (class, teacher and room double-booking, teacher availability, long breaks)
before it is shown. If it finds a clash it takes the clashing sessions out and places them again, and repeats until none is left.
It then tries to remove every *Extra* room and *Substitute needed* period by re-planning around them.
The Timetable step has a **Re-check and fix clashes** button (it also runs by itself after Generate), and `/api/repair` does the same for any timetable.
"The two lab batches could not run at the same time" is a preference, not a clash, and is shown separately.

## Theory once a day

A theory subject never appears twice on the same day for a class, at every step, including the guaranteed last step and the self-repair. The only exception is a subject with more sessions a week than there are working days. The Generate checkbox now only controls labs.

## Look and feel

The interface uses a professional application skin: a fixed app bar with Timetable and About pages, an animated welcome screen, light and dark themes, and a footer. An **About** page describes the system. To show support contact details there, set `ABOUT.contact` in `static/index.html`. Only the visual layer was changed; the solver and rules are untouched.

## Input problems are adjusted, not refused

Only genuine mistakes in the file (an unknown teacher, a bad L-T-P value, a missing Setup row) stop the upload. Anything that is merely too much for the week is accepted and handled by the app:

- **A class needs more periods than the week has**, or **a teacher has more load than available time**: the app places as many periods as fit, nothing is ever double-booked, and the leftover periods are listed on the Timetable step (or marked *substitute needed* for a teacher).
- **Lab rooms too full**: the extra labs go into *Extra Lab* rooms and the Timetable step says how many real rooms to add.

## Lab batches and subjects without a teacher
- While one batch of a class is in a lab, the other batch is put in a *different* lab at the same time (B1 DBMS Lab / B2 OS Lab, then swapped). Only project/seminar type periods may run for all batches together. If teacher clashes make this impossible, the generator falls back and runs the same lab side by side only as a last resort.
- A subject with no teacher (e.g. a skill lab) is still timetabled. Leave all its teacher cells empty (it then goes to every section) or type `-` (also `none`, `nil`, `tba`) in the sections that have it.
