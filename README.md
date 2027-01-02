# Stationkeeper Macros

A menu and a bookshelf for the macros in a Word template.

- **The menu** (`StationkeeperMacros`): search as you type, sort by category, A to Z, most used or recent, filter by what a macro affects or by its tie to Stationkeeper, read what it does, and run it. It can stay open beside the document, and shows which Stationkeeper effort folder it reads.
- **The admin** (`StationkeeperMacrosAdmin`): see every macro in the template, then give each one a title, description, category, keywords, what each one affects and whether it changes the document, and choose which ones show in the menu. Set and order your own categories, export the catalog to Excel and back, and check for macros that were added, moved or removed.

It works with whatever macros are already in the template: one module or many. It never edits your code. Part of the Stationkeeper suite and separate from the Stationkeeper app.

## What is in a release

| File | What it is |
|---|---|
| `Stationkeeper Macros Kit.dotm` | The kit, plus installers that copy the menu and admin, and the Stationkeeper Tools, into any template |
| `Stationkeeper Ribbon.dotm` | Optional (1.6.0): a small add-in that puts a **Stationkeeper** tab on Word's ribbon. Leave it out where add-ins are not allowed |
| `Import files/` | The same pieces as files (`SK_Macros.bas`, `frmSKMenu.frm/.frx`, `frmSKAdmin.frm/.frx`, `frmSKBrand.frm/.frx`) for importing in the VBA editor, and `Stationkeeper Tools/` with the tool modules and forms |
| `Read me first.txt` | Short version of this page |

## Add it to a template

**Work on a copy of the template first.** Both ways make a dated backup anyway.

**Way 1, no VBA editor (Word's Organizer):**
1. Save `Stationkeeper Macros Kit.dotm` somewhere Word trusts for macros. If it came from email, Teams or the web, right-click it > Properties > tick **Unblock** > OK first.
2. In Word: File > Open the kit. Enable macros if asked.
3. View > Macros > `StationkeeperMacrosInstall` > Run. Pick your template (it must be closed, or open and saved).
4. The kit adds four items to the template: module `SK_Macros` and forms `frmSKMenu`, `frmSKAdmin` and `frmSKBrand` (the Stationkeeper look). Running it again updates them. `StationkeeperMacrosRemove` takes them back out.

The kit's own menu (open the kit, then `StationkeeperMacros`) lists the installers and **Add Macros From Template**, described, under the category **Install and add**.

**Way 2, VBA editor:** open the template, Alt+F11, File > Import File, and import the four files from `Import files/`. Keep each `.frx` beside its `.frm`. Save the template.

## The Stationkeeper look and the ribbon tab (1.6.0)

**Finding a macro (1.16.0).** One row of filters:

| Filter | Choices |
|---|---|
| Search | Type any words: name, description, category, what it affects |
| Application | All, Word, Excel, PowerPoint |
| Category | The categories set in the admin |
| Sort by | Category, Name, Most used, Recent |

The "What it affects" filter is gone; Search still finds those words. The Show filter (Stationkeeper or Other) is gone; the diamond marks in the list still say which macros are made for Stationkeeper.

**The standards the tools read (1.16.0).** Two lines at the bottom of the menu, each with its own **Choose...**:

- **Global Standards:** the app's `Global Standards.xlsx`. Always needed.
- **A workbook says what it is (1.22.0).** Its Read me tab may carry the line **This workbook is** with Global Standards, Effort Standards or Program Standards, and **It belongs to** with a name. The tools go by that line, not by the file's name, so a workbook can be renamed or copied. A workbook that says it is an effort's or a program's is refused as the Global Standards, and the other way round. A program's workbook is chosen on the same line, which then reads "This program's standards". A workbook with no such line is read as before. Nothing is hidden in the workbook.
- **Found by its folder (1.23.0).** With no effort's workbook pointed to, the tools look in the folder of the document in front, then in up to three folders above it, for a workbook that says Effort Standards or Program Standards (or carries the older name Effort Formatting). The first one found is laid over the Global Standards; every report says it was found by the document's folder, and the menu's line names it. Pointing to a workbook always wins. Two such workbooks in one folder: none is used, and the report says so. A document that is not saved gets no search. The search never looks in a drive's top folder, a share's top folder, or your own profile folder. What each workbook says is kept on the PC by its date and size, so Excel is opened only for a new or changed workbook. The Global Standards are still chosen by pointing.
- **Plain column names are read too (1.24.0).** A workbook may name a column the older way (Align, Fmt, Edges: top) or the new, plain way (Alignment, Number format, Edge above). The tools read both and get the same values. A table type may say which rows it has in yes or no columns and name the look each uses. An effort's Phrases, Placeholders, Ignore, Compliance words and Page limits rows are now laid over the Global Standards. A Draft or Retired phrase is not flagged. On Fonts allowed a row is told apart by its Name and its Used for together. The tools still write the older names: no workbook changes shape.
- **A table type's own look is laid over the kind's look (1.27.0).** When a table type names the look one of its kinds of row uses (Header look: Shaded header), that kind first takes the look called by its own word (header), and the named look is laid over it: only its filled cells count. A blank cell means "not changed"; **none** in an edge cell takes the line away. So in an effort's workbook a type's look need hold only what the effort changes, as Stationkeeper 4.58.0 writes it; in the Global Standards it holds the whole look and the result is the same. Before 1.27.0 the named look replaced the kind's look, so a blank cell there meant no line.
- **Styles are told apart by Name and Set (1.32.0).** On the **Styles** sheet a row is told apart by its **Name** and its **Set** together (his answer of 2026-12-03, as Stationkeeper 4.110.0 reads the sheet; the column lists, rule 9). A blank Set means in every style set; a named Set means that set only. Which row a style comes from: the set's own row; else the name's row with a blank Set; with no set named, the blank-Set row, else the name's first row, as Stationkeeper reads the standard's row. **Check This Workbook** names a Name repeated with the same Set, and no longer one whose Set differs. An effort's workbook is laid over the Global Standards' row of the same Name and Set only. **The style set in use** is the **Style set** that the **Templates** sheet names for the template the document is attached to (an Approved row named as the template is, without its extension); with no such row, no set is in use. **Capture Styles** then checks each style against that set's own row or the row in every set, says which, and adds a missing style as a Draft row with that Set; a style only another set holds is added for this set beside it. With no set in use Capture works as before: any row of the name is there, and a new row has a blank Set. A row is still never changed.
- **Capture Styles writes the agreed forms (1.31.0).** A captured style's row now holds its **Tab stops**, its four **borders** and its **Shading** as Word shows them, in the forms agreed on 2026-12-03 (`0.5; 3.25 Center; 6.5 Right Dots`; `0.5, 1F3864, Double, 4`), and the 16 values a style can only set itself: Strikethrough, Double strikethrough, Superscript or subscript, Character spacing, Kerning from, Character shading, Do not check spelling, Outline level (`Level 2`, `Body Text`), No hyphenation, No space between paragraphs of the same style, Automatically update, Locked, Show in the Styles gallery, Semi-hidden, Unhide when used and Order in the gallery. These are read from the style's own definition, never from the style it is based on, as Stationkeeper 4.109.0 reads them. **Type** reads Paragraph or Character. **Theme font** and **Linked style** are left blank, as Stationkeeper leaves them for a style it learns from a file. A tab stop whose leader the agreed words do not name (heavy, middle dot) keeps the whole cell in the bracket form in points, which both tools read. In a workbook with no column for one of these values, the values a style sets itself go into Other Word settings as Stationkeeper holds them; tab stops and borders are then left out. **New Workbook** gives the nine agreed choice columns their drop-downs, by tab. A style already on the Styles sheet is still never changed, and the workbook's Format line is left to Stationkeeper.
- **Tab stops, borders and choice words in the forms agreed with Stationkeeper (1.30.0).** The tools read the forms agreed on 2026-12-03, as well as the older ones. A **Tab stops** cell: each stop's position in inches, then the kind (Left, which may be left off; Center, Right, Decimal, Bar), then the leader (Dots, Dashes, Line), stops separated by semicolons: `0.5; 3.25 Center; 6.5 Right Dots`; a stop a style clears from its base is `Clear 0.5`. A **border** cell (Border above, below, left, right): the width in points, the color, then the line (Single, Double, Dotted, Dashed, Dash dot, Dash dot dot, Triple, Thick) and the distance from the text in points if needed: `0.5, 1F3864` or `0.5, 1F3864, Double, 4`; None takes a line away. The words of nine choice columns: Type (Paragraph, Character, Table, List), Outline level (Body Text, Level 1 to Level 9), Superscript or subscript, Theme font (Body, Headings), Vertical alignment (Top, Center, Bottom), Orientation, Caption position (Above, Below), Separator (Hyphen, Period, Colon, Em dash, En dash) and a phrase's Level (Banned, Avoid). Letter case does not matter. The older forms are still read: tab stops in inches alone, the app's lower-case words and its bracket form in points; a border as `1 1F3864`; a separator written as the mark itself. What it changes in use: Table looks' tab stops now take their kind and leader; a caption separator written as a word (Em dash) puts its mark in the caption, where before the word itself would have gone in; Banned Phrases Review reads Banned or Avoid in any letter case. **Check This Workbook** names each such cell it cannot read, with its tab, row, value and why, and says how to write it; a bare number in Outline level is named, not guessed at. Stationkeeper writes them since 4.109.0, and Capture Styles since 1.31.0.
- **An effort's change to a Global table type's look keeps the Global type's own change (1.29.0).** When an effort's workbook names another look for a kind of row of a type the Global Standards already gave a look of its own (Header look: "Kp header" where the Global said "Shaded header"), the kind's own look comes first, the Global type's look over it, and the effort's over that, filled cells only. So an effort that changes only a fill keeps the Global type's text color and the lines it takes away, as Stationkeeper does.
- **The effort's folder, in the app's words (1.28.0).** The strip and the question window say **Link the effort's folder...**; **Refresh** is now **Check now**; reports say "(the effort's folder: current)" where they said "effort data"; the kind of macro is **Needs the effort's folder**, and a macro marked in the older words keeps its mark. When the `Stationkeeper Data` folder inside the effort's folder is picked, the strip names the effort's folder. What the tools read is unchanged.
- **Choices in Word's own words (1.26.0).** Capture Styles writes Alignment as Left, Centered, Right or Justified and Line rule as Multiple, Exactly or At least; Capture Heading Numbering writes Number format as 1, 2, 3; I, II, III; i, ii, iii; A, B, C; a, b, c or Bullet, as Word shows them and as the Stationkeeper app writes them from 4.58.0. The older words (both, exact, atLeast, decimal, upperRoman and the rest) are still read. A cell is compared by what it means, not by its text, so a heading numbered 1, 2, 3 in the document and "decimal" on the sheet are the same, and writing leaves such a cell as it is. A value that goes into **Other Word settings** (a workbook with no column for it) keeps the app's older word there, because the app reads that cell as it is. Stationkeeper 4.57.0 or later reads Word's words; an older Stationkeeper does not, so update the app on a PC before it opens a workbook these tools have written to.
- **Plurals count, and the app's fixes find text around a line break (1.40.0, with Stationkeeper 4.211.0).** Acronym Quick Check missed a plural: "the RFPs" before "Request for Proposal (RFP)" was not a use, so the later spelled-out place looked like the first use. A plural is now a use of its term, the earliest place is the first use whichever way it was found, and "(SOWs)" spells SOW out. First Use and Fix all answered Fix find the app's words around a line break (Shift+Enter), a non-breaking hyphen or a tab, which the app now reads as Word writes them.
- **Mixed-case terms: ConMon, DevSecOps, DoD, PoP (1.39.0, with Stationkeeper 4.210.0).** Acronym Quick Check looked only for words in capitals, so a term in mixed case was never listed, in brackets or not. It now also lists terms such as DoD, PhD, DoDAF, PoP, SoW and DoE (a word in mixed case that is not a slip of the keys such as ThE or AnD), and short capitalised pieces joined: ConMon, DevSecOps, NetOps, FedRAMP, each piece two to four letters. It also lists hyphenated names such as Wi-Fi and No-Op, but not a prefix before an ordinary word (Re-Do, Co-Op, Pre-Bid; Word's own dictionary decides). Ordinary joined words with a longer piece (PowerPoint, SharePoint, JavaScript) and names (McKay, DeVos, LaRue, MacBook) are left out. The app's scan finds the same.
- **Several forms in one cell, and the lists at the front (1.38.0, with Stationkeeper 4.206.0).** Acronym Quick Check reads a term cell of the team list (the Acronyms sheet, or the app's export named in AcronymList) as the app does: DEV (Dev), and DEV/Dev, DEV, Dev, DEV; Dev, DEV or Dev, DEV | Dev or a line break between them when every piece has the same letters once case, periods, hyphens, ampersands and spaces are set aside, are forms of one term, each with the cell's meaning. A/C, C2/C4, CDRL/CDRLs and S/S stay one term as typed. It leaves out the document's own list tables, wherever they sit: a table whose top row names Acronym or Abbreviation, or a cell of list words only with Unit, Symbol or Measurement that is the whole top row ("Units of Measure", "List of Symbols") or the term column followed by a meaning column ("Unit | Meaning"; not "Unit Price" or "Item | Unit | Qty"). The report says how many places it left out.
- **Right forms from the Wall of Truth (1.46.0, with Stationkeeper 4.249.0).** **Mark Wrong Forms** (Acronyms) reads the right forms the app publishes for the linked effort (the Wall of Truth's Term and Name rows with Never write forms; rules.json `right_forms`) and puts a comment on each place the document writes a Never write form: **Write PoP: incorrect letter case.** when only the capitals differ (matched as written, so PoP itself is never marked), else **Write PoP: misspelling.** (matched in any capitals). Whole words, the body text only; a place that already has the comment is not marked again. It changes no text; one Ctrl+Z takes the comments off. **Add to exclusion list**, Every effort, now writes an ordinary word to the Global **Ordinary Words** list (Ordinary Words.xlsx beside Exclusion Lists, as Stationkeeper 4.233.0 keeps it) instead of the old Terminology tab (open item 197).
- **No list named Team (1.49.0, with Stationkeeper 4.257.0).** Lists are Global or Effort, never Team (his rule, 2026-12-20). The menu shows **Import Global Styles**, **Load Global Dictionaries** and **Convert to Global List**; the old macro names still run, so buttons and keys keep working. The standards workbook is the **Global Standards workbook** everywhere, and the acronym reports' columns are **On the acronym list** and **Meaning**.
- **First use: Accept or Deny (1.47.0, with Stationkeeper 4.250.0).** The First Use window says **Accept** and **Deny** (were Fix and Leave as it is), as the app does, and **Make all accepted** (was Fix all answered Fix). A Used before it is spelled out finding that is never spelled out in the volume says **Missing first use**. The answers kept are the same, so the app and Word stay one set of answers.
- **First use tightened (1.44.0, with Stationkeeper 4.232.0).** The First Use window knows the app's two new findings. **Below the first-use number**: a term used in the running text fewer times than the first-use number (3 unless the effort or volume says otherwise) is written out instead, so its buttons are **Write it out here** and **Keep the acronym**, as for Used once. **Spelled out differently**: the draft spells the term out in other words than the list (not just & for and, a comma or a capital, which count as the same); **Fix** puts the list's words in as a tracked change, **Leave as it is** keeps the draft's. A fix changed in the app (Change the fix...) comes to the window as that changed fix. Acronym Quick Check adds two columns, **Uses in running text** and **Needs first use**, read against the setting **FirstUseNumber** (3 when blank), and says how many terms are below it.
- **Cross-reference fixes (1.48.0, with Stationkeeper 4.253.0).** **Apply Cross-reference Fixes** (Technical Edit; Cross-references from 1.67.0) applies what the app's Copy Review accepted for this draft (`Stationkeeper Data\xref_fixes.json`): out-of-date references are updated, broken or wrong ones are pointed at the target chosen in the app (its bookmark, or Word's own cross-reference to the heading or caption), and references typed by hand are made into cross-references. It runs on the draft or its edited copy with tracked changes on, then a report lists each one with its page and any it skipped with why. One Ctrl+Z undoes it.
- **Acronyms used once (1.41.0, with Stationkeeper 4.211.1).** On the First Use window a finding the app calls **Used once** (the acronym appears in one place only) has two buttons, as in the app: **Write it out here** makes the app's change as a tracked change (a spelled-out form loses its acronym; an acronym standing alone becomes its meaning), and **Keep the acronym** keeps it, spelling an acronym that stands alone out there as "Meaning (TERM)". There is no default and no write out all: each place is answered on its own. One whose only use is in a picture says so and changes nothing. The answers go back to the app, which marks a term written out as Written out on the effort list. Acronym Quick Check marks each term used only once and counts them.
- **Fix Dashes and Numbers, Fix List Punctuation, Fix Heading Case (1.50.0, with Stationkeeper 4.262.0 to 4.264.0).** Three Technical Edit tools that fix in Word what the app's Copy Review finds, by the same rules and the values on the Rules page. **Fix Dashes and Numbers** opens a window that lists, in groups, break dashes, number ranges (en dash; from 10 to 20), e.g. and i.e. with a comma, periods and commas inside quotation marks, US or U.S. (as Rules allows; with both allowed, the less used form in this draft), prefixes closed up, -ly words and compounds, unit symbols, numbers before units and data rates; tick and press Fix for plain edits in one Undo. **Fix List Punctuation** puts vertical lists to Chicago 6.140 to 6.142 (or the list rule on Rules): capitals as tracked changes with comments, end marks and the lead-in colon as plain edits. **Fix Heading Case** puts each heading in the case Rules gives its level, tracked with a comment naming the rule. From 1.65.0 the number of a table, figure, exhibit, section, appendix or attachment (Table 2-1; Tables 2-1 to 2-6) is never taken for a range of numbers.
- **Technical Edit Window (1.59.0, with Stationkeeper 4.341.0).** One window for the whole technical edit, under Technical Edit, open beside the document. The upper list has a row for each kind of edit whose rule is on, with how many were **found**, **fixed** and **left**; picking a row lists its places, each with its page, the words around it and its fix, and **Show** takes the document there. Nothing is ticked at the start. **Fix** makes the ticked changes in one Undo step: words are tracked changes with a comment naming the rule, marks are plain edits. The fixes are the separate tools' own (Fix Dashes and Numbers, Keep Together, Fix Capitals, Fix List Punctuation, Fix Heading Case, Banned Phrases, Apply Cross-reference Fixes), which stay in the menu, plus new ones: quotation marks and apostrophes (Smart or Straight, as Rules says; '90s curls the right way, hidden words and field codes are never touched), feet and inches (straight marks, or the words ft and in, as Rules says), extra spaces, spaces before punctuation, doubled words, serial commas, numbers in words or numerals, and numbers touching their unit (5kg). **By Hand** lists what no macro fixes (passive voice, long sentences, voice, claims), from the app's Copy Review of this draft, found again by its words. With no effort linked, or a document Copy Review has not read, the window says what was not checked. What was found, fixed and left is written for the app in the effort's data (`tech_edit_word.json`: counts, who and when, never the document's words); the app's next Copy Review decides what is done. **Typography Sweep** now reads spaces and quotation marks with the same scan.
- **Standards set for one volume (1.78.0, with Stationkeeper 4.383.0).** The rows an effort's workbook sets for one volume alone (the Volume column) are used in a document that says it is that volume: a Response Setup the app made keeps its volume kind, and an older one its volume's name. They go over the effort's rows for every volume. In any other document they are not used, and the report says how many. **Check People's Names** also reads the text boxes inside headers and footers. Every technical editing check now also finds its places in a paragraph that a floating picture or text box is anchored to; before, those places were left out and counted as places Word could not point to.
- **People's names (1.77.0, with Stationkeeper 4.382.0).** **Check People's Names** (Technical Edit) lists each place a person's name is misspelled (one letter off; two in a longer name; two letters swapped) or a full name is written another way (Bob Tanner for Robert Tanner), and why. The right names are the ones the app keeps for the effort: Resumes, Customer contacts, the Response Team and the Author List, sent with the effort's rules as name and where from, nothing else. Names on none of them are compared with each other, and with no list the window says so. It reads the text, tables, captions, notes, text boxes, headers and footers; not customer text, quotes, field codes or hidden words. A last name alone is listed only when misspelled. Tick and press **Fix**: tracked changes, each with a comment where Word takes one (not in a header or footer); a place with more than one right spelling asks for one. **This is right** keeps a name as written for this effort only (`names_right_word.json` beside the effort's data; the app marks it Added from Macro); nothing goes to a Global list. The Technical Edit Window and the Deck Technical Edit Window have the same row, and the app's Copy Review finds the same places. Also: a report says when an effort is linked but no Global Standards workbook is chosen, and that a cell left empty in the effort's workbook keeps the Global value.
- **A paragraph with a comment (1.77.0).** The technical edit macros read past a comment's mark now. Before, in a paragraph with a comment, words deleted as a tracked change were read again after a fix, and a place after the comment could be left out.
- **An effort's own standards, whole (1.76.0, with Stationkeeper 4.380.0).** The app now writes every value of an effort's own set to its `<effort>_Effort_Standards.xlsx`: fonts, settings, captions, table looks, page setups, numbering and a style set's own rows, not only its styles. The macros lay it over the Global Standards as before, and a row the effort marks **Retired** now takes the Global row out; the line at the top of a report says how many rows were taken out, and reports that name the Global Standards say when an effort's workbook is laid over them. A Draft or Retired page setup or style no longer fills the values the tools offer. **New Workbook** refuses what the columns do not accept, with the app's own message (a choice from its list, a number inside Word's limits or = and a Settings name, TRUE or FALSE), and has the **Allowed values** tab that lists them. **Check This Workbook** names each cell that cannot be used with its tab, row and column, what was typed and what it accepts, word for word as the app does. It never changes a cell.
- **The last small faults (1.75.0, with Stationkeeper 4.379.0).** The **Deck Technical Edit Window** opens narrower, down to about three quarters of its width, when the free side of the screen is too narrow for it, so it stays clear of PowerPoint. **Pre-Delivery Leftovers** lists at most 300 of Stationkeeper's own tag rows, as it does for its other rows, and counts them all.
- **Small faults put right (1.74.0, with Stationkeeper 4.378.0).** **Metadata Clean Copy** says when a cross-reference in the copy is broken, and **Pre-Delivery Leftovers** lists them: the open document can still show the old words where the copy shows "Error! Reference source not found." The **Deck Technical Edit Window** opens beside PowerPoint where the screen has room, else in the lower right corner; once a format check has run, its line says how many are left; text with no language set reads **No language set**. **Deck Font Audit** calls an allowed font used only for East Asian or complex script text Allowed, not Listed only. **Show Choices on Purpose** gives a second choice with the very same words its own comment. The Technical Edit window says when Word stopped on a cross-reference fix. The menu's link line no longer takes the app's `effort-data.schema.json` for a conflicting copy. Buttons read **Write It Out Here**.
- **Fonts and typed captions put right only where they can be (1.73.0, with Stationkeeper 4.375.0).** **Deck Font Fix** and the **Deck Technical Edit Window** set text back to the deck's theme font only when that font is on the Fonts allowed list. When it is not, the text stays as it is, the message names the theme font and says what to do (apply the Global template, or add the font to Fonts allowed; for the speaker notes, which have a theme of their own, change it under View > Notes Master > Fonts), and the window lists it under By Hand, as **Fonts the theme cannot put right**. **Caption Numbering Check** and its fix, and **Update Field Codes** on a document from the effort's template, now also take captions typed by hand in any style, as Caption Audit does. The heading of the zip's `Read me first.txt` always names the version in the zip.
- **Deck Technical Edit Window (1.72.0, with Stationkeeper 4.367.0).** The Technical Edit window for the deck open in PowerPoint, under PowerPoint. It reads the words on every slide (text boxes, tables, SmartArt, grouped shapes, hidden slides) by the same writing rules as in Word; a **Slides** column on Rules turns a rule off for decks only. Speaker notes are a group of their own. Pick a kind to see its places by slide, **Show** goes to the slide and selects the words, and nothing is ticked at the start. The first **Fix** saves one copy, "<deck> - edited <date>.pptx", beside the deck and opens it; every later fix goes into that copy, and the first deck never changes. Only the letters that differ are changed, so bold, italics and links stay. Each slide with words changed gets one comment with the old and new words, and "<copy> - changes.xlsx" lists every change by slide. **Format** holds the deck checks that have a fix: template layouts, fonts, slide numbers, footer and marking, moved placeholders, stretched pictures, language and table style. They take a few minutes on a deck of several hundred slides, so each is read when you pick it and press **Check** (All Format Checks reads them all), and their fixes go into the same copy. **By Hand** lists what no macro fixes: Copy Review's findings, and what the deck checks only report. Shapes that share a name on a slide are fixed together. Words in charts and pictures are not changed, a deck opened from a web address is refused (save it to a folder first), and the window hides when Word is minimized. The separate deck macros stay in the menu and still save a copy each.
- **What the checks now find (1.71.0, with Stationkeeper 4.356.0).** **Caption Audit** reads captions typed by hand in any style ("Table 1 - Affected parts"), so the table has a caption and the typed number is listed. **Typed Lists Finder** lists a number typed in a heading, and an "o" with a tab after it. **Table Roles Check** and **Fix This Table** know a Total cell that starts with an empty line, and the check says how many number cells are not aligned as the standards say. **Cross-references** lists "see section 3.2" when the document has a section 3 and no 3.2; a section of another document is not listed. **Typography Sweep** finds double spaces in a document with tracked changes. **Deck Overlap Check** finds two pieces of text over each other, **Deck Alt Text Audit** lists alt text that is only a file's name, and **Deck Delivery Check** counts the slides against a Page limits row for slides, a briefing or an oral presentation. **Book Check** finds a number typed over a formula and a formula that reads an empty place, and lists rows added or missing when the customer's blank form is open in Excel too. **Banned Phrases Review** says "starter list" only when no workbook gives a phrase. **Remove Unused Custom Styles** and **Work PC Proofs 1 to 4** left the menu; Delete Unused Styles does the first one's job.
- **Font checks read Fonts allowed, and clean copies are kept (1.70.0, with Stationkeeper 4.354.1).** **Font Not Allowed**, **Deck Font Audit**, **Deck Font Fix** and **Book Font Audit** read the **Fonts allowed** tab of the standards workbook, and the older Fonts tab. Before, they read only a tab named Fonts, so with the app's workbook every font passed. **Metadata Clean Copy** never replaces an earlier copy: the next one is "<name> - clean (2).docx", and the message says the earlier one is as it was. When the document has changes not saved yet, it says that they are in the copy.
- **A clean copy without Stationkeeper's hidden tags (1.69.0, with Stationkeeper 4.353.0).** Stationkeeper keeps small hidden tags in a document while it is written: which Quick Part a table or header came from, that a table's rows are set, and the template's name. **Metadata Clean Copy** now takes them out of the copy it saves. The open document keeps them, and Word's own bookmarks for the contents and cross-references stay in both. **Pre-Delivery Leftovers** lists the ones in the document, a row for each kind.
- **Sections that keep their place (1.69.0, in Update Field Codes, with Stationkeeper 4.353.0).** Documents made by Make the Setup carry a hidden tag on each heading that says which section of your outline it is, so Submission Check still knows a section after its heading is reworded or moved. If a tag is lost, for example when a heading is deleted and typed again, **Update Field Codes** puts it back and lists it, but only when exactly one heading has the section's words. Two alike, or changed words, are listed and left to you. A document made before this gets its tags the same way, where a heading matches your outline exactly. A heading typed in front of a tagged one does not take its tag; if the tagged one was reworded as well, both are listed and left to you (1.69.1). After a tracked move is accepted, press Update Field Codes once, because Word drops the tag then. A tag that came in with text from another effort is left alone.
- **Cross-references (1.68.0, with Stationkeeper 4.349.0).** Insert Cross-reference is now **Cross-references** (Cross-references), one window beside the document. The list has every reference: what it reads, whether it is Broken, Old number, Typed or OK, and where it points; the one picked shows its sentence and its target. **Point It Elsewhere** picks another table, figure, exhibit or section, **Make It Live** makes a typed one follow its target, and **Fix the Sure Ones** puts right every one with a single answer; a typed reference is changed only when you press Make It Live. **Insert** (and **Insert Cross-reference** on the right-click) adds a new one: the number, the number alone, with its title or the title alone, with or without its page, first through last, or a list. The joining word starts as the one on Rules and can be changed for one range: through, to, an en dash or your own. One Ctrl+Z undoes each press, and looking changes nothing.
- **Update Field Codes: a list you can act on, and page numbers by section (1.68.0).** What it did and what it left shows in a window, those to look at first, with **Make a Report** for the Word document it was before. **Choose Now** opens Cross-references on the ones it could not place. A section number put beside the page number in a footer or header by hand (a heading field, or typed) comes out, because Word's own page numbering by section shows it now and the table of contents then reads the same: 4-39. Each is listed.
- **References that hold (1.67.0, in Update Field Codes).** **Update Field Codes** (Field Codes) is the new name of Fix Numbers, and it does what Safe Update All Fields did, so there is one update button. Pins and shortcuts to either still work. It remembers, inside the document, what each cross-reference points to: the caption or heading, its words and its section. When a caption or heading is moved, deleted and typed again, or gets a line typed into it, the next press points every reference to it again, and lists what it put right. It does that only when exactly one caption of that kind, or one heading, has the same words. Two alike, or changed words, are listed with the closest matches and left to you. A document with no memory yet uses the last draft filed in Stationkeeper 4.347.0 or later. References stay Word's own, so the document works without the macros, and Metadata-Clean Copy takes the memory out. On another template nothing is repaired; lost references are only listed.
- **Insert Field Code (1.67.0, with Stationkeeper 4.347.0).** **Insert Field Code** (Field Codes, and on the right-click with the Stationkeeper tab) is a window with a list in plain words, the same one as Rules, Field Recipes in the app: Page 3 of 12 for this volume, the heading this page is in, table number by chapter, a number that counts up by itself. Pick one, answer one or two questions, read the example, and Insert puts it at the cursor, in the text or in a header or footer. The code is written for you and shown under the example. When the document lacks what the field needs (a style, a numbered heading, a title), it says so and puts nothing in.
- **Field Code Report leaves Word's view alone (1.67.0).** After it ran, Word showed field codes in every new document, in later sessions too (1.66.0 did this). It no longer does. If Word still shows them, Alt+F9 in a document turns them off.
- **Insert Cross-reference (1.67.0, with Stationkeeper 4.345.0; part of the Cross-references window from 1.68.0).** Cross-references and field codes are now two categories in the menu, each with its own tool. **Insert Cross-reference** (Cross-references, and on the right-click with the Stationkeeper tab) opens a window: pick tables, figures or exhibits, then one, with or without its page, the first and the last, or the ones in a list. The bold line shows the words before they go in: Table 2-3 on page 14, Tables 2-1 through 2-6, or Tables 2-1, 2-3, and 2-4. Every number is a live cross-reference to its caption's number, so it follows when captions move or are added. The joining word (through, to or an en dash) is the Rules row of the app; through when no effort is linked. **Apply Cross-reference Fixes** now makes live the ranges and lists accepted in the app's Copy Review, and links Appendix A or Volume II to a heading whose number is typed in it. When a number's target is not in the document, nothing in that range is changed and the report says why.
- **Quick Parts, Fix This Table and Fix Numbers (1.66.0, with Stationkeeper 4.344.0).** The app hands the effort's Quick Parts, its table designs and Formatting's caption and page number rules to Word. **Quick Parts** (Layout) is a window beside the document: search, insert at the cursor, save the selection as a new Quick Part or in place of one (whole paragraphs and whole tables, for this effort only; the app takes it in, marked Added from Macro), and a list of the ones in the document that have changed since they were put in, updated one, some or all. A table takes the new look and keeps its words; a header, footer, cover or marking is put in new, with its fill-in boxes filled in again. **Fix This Table** (Tables) gives the table at the cursor the look of a table Quick Part, row by row: styles, fonts, fills, lines, widths and the caption's number. Typed fonts and sizes come off; words, merged cells, italics and symbols stay. The table remembers its design, a first row it can't read is asked about once, and **Fix Every Table** works in a copy. **Fix Numbers** (Fields; Update Field Codes from 1.67.0) makes typed captions real, puts caption and page numbers to Formatting, and refreshes lists and cross-references; it also runs before a PDF is made. A document is changed only when the template attached and the template named in the file are both the effort's; otherwise only fields already there are refreshed, and the message says why. No tool puts a Word table style on a table, asks for one or reports a table for lacking one.
- **Ten tools from your own macros (1.65.0).** Each says how many it will change before it changes anything, one Ctrl+Z puts it back, and what deletes works in a copy unless you untick that. **Change Fonts and Spacing** (Styles) and **Page Setup** (Layout) fill each box with the effort's or the Global value, say which, and let you pick another for this document only. **Find and Highlight** (Technical Edit) finds words, placeholders, styles, fonts, marks or headings, highlights or selects them, clears highlighting and keeps searches by name. **Clean Up Document** (Before delivery) lists eleven kinds of leftovers to tick. **Export Comments and Changes** (Before delivery) writes comments, tracked changes, deck comments or speaker notes to Excel or a Word table. **Save Part as a New Document** and **Content Past the Margins** (Layout), **Restart List Numbering** (Styles), **Cross-reference: Number Only** (Cross-references) and **Deck Layouts** (PowerPoint) are the rest. **Pagination Check** also lists widows and orphans, and **Table Standards Audit** asks for the most characters a cell may hold.
- **Template sets (1.58.0, with Stationkeeper 4.335.0).** There can be several Global template sets. The first is `Global Standards.xlsx`; another has a workbook of its own beside it, `<set's name> Template Set.xlsx`, with the standards tabs only. An effort's or program's workbook names its set on its Read me tab (**It starts from**). The tools read the Global Standards, put each tab the set's workbook fills in the place of the Global one, then lay the effort's values over that. Lists and fields stay Global. There is nothing to choose. Reports name the set, and say so when its workbook is not beside the Global Standards, which are then used in its place.
- **Choices made on purpose (1.57.0, with Stationkeeper 4.315.0).** **Show Choices on Purpose** (Acronyms) reads what was marked On Purpose on the app's First use for this volume (`Stationkeeper Data\on_purpose.json`) and puts a comment by Stationkeeper on each one's words, with the reason, so the person editing keeps them. Run again, its own comments are replaced, never doubled; a choice whose words are not here any more is counted. **Take Out Stationkeeper's Comments** (Acronyms) takes out every comment by Stationkeeper before the volume goes out: these, and the setup's references for authors. Comments by people stay, and so does one of ours that a person replied to. Neither changes the text, and one Ctrl+Z puts either back.
- **Fit to Page Limit (1.56.0, with Stationkeeper 4.301.0).** **Fit to Page Limit** (Layout) opens a window beside the volume. It has Word count the pages against the volume's limit and names the pages the limit does not count (as set in the app's Submission Check, or its sections and numbering). **Sizes and spacing** lists what is looser than it must be, each with what the RFP says and about how much it saves: font size, line spacing, space between paragraphs, space around tables, figures, captions and headings, and margins wider than the RFP's. The tightest value offered is the looser of the RFP's smallest and the page-limited value on Rules; with no RFP rule it says so. **Tighten Ticked** changes the styles for the whole volume (text formatted by hand is its own line), each fix its own Undo step, and Word counts again; **Undo Last Fix** goes back one at a time. Half-empty pages, empty paragraphs, forced breaks, short last lines, tables whose rows cannot break, and anything tighter than the RFP allows are listed for a person, with **Show**. While the volume is over, each section is listed against its page budget for the volume lead. It never cuts words, and it writes no list or rule; the last count is kept in the effort's data (`page_count_word.json`). The final PDF's count settles it.
- **Buttons and tabs in title case (1.55.0, with Stationkeeper 4.290.0).** The menu's, the admin's and every tool window's buttons and tabs, and the ribbon tab's labels and right-click entries, are in title case as in the app (his words 2026-12-21: "I want first letter capitalized titles and button text"; his card 2026-12-22 "Chicago: small words lower"): Add to Exclusion List, Link the Effort's Folder..., Write It Out Here. `SK_Title` (menu and admin) and `SKW_Title` (the tools) raise first letters only: small words stay lower case inside, and a word with a capital inside, a numeral, or a dot, underscore, slash or @ is kept as written. Messages, labels and tick boxes stay as sentences.
- **Unit powers (1.54.0, M-UP, with Stationkeeper 4.279.0).** **Fix Dashes and Numbers** has a ninth group, **Unit powers**: a unit symbol, `^` and a whole number (in^3, m^2, ft^2, s^-1; a minus sign allowed, no space) loses the `^` and the power is set superscript (Font > Superscript), as plain edits in one Undo. It reads tables and headings too, where units are written; x^2 and m^ 2 are left alone. Rule `unit_power` on Rules (guide NIST SP 811) turns it off.
- **Wrong forms with a caret (1.53.0).** **Mark Wrong Forms** now finds a Never write form that holds a `^`, such as in^3 written on the Wall of Truth as the wrong form of in³. Word's Find reads `^3` as a code, so 1.46.0 to 1.52.0 never marked it; the form is now passed to Find with `^` doubled, as First Use already does.
- **Captures go to the effort only (1.52.0, with Stationkeeper 4.269.0).** Capture Styles, Capture Banned Phrase, Capture Heading Numbering and Add to exclusion list keep what they capture for the linked effort only (`phrases_word.json`, `headings_word.json`, `styles_word.json` in its Stationkeeper Data folder; the Exclusion List row in the effort's workbook). The app takes them in when a page opens or its window comes back to the front, marked Added from Macro with the document and date. No macro writes a Global list. Convert to Global List is renamed Apply List Styles under Technical Edit, and the Lists category goes. On a template update, a Stationkeeper Tools row still holding an older release's shipped title or category takes the new one; admin edits stay.
- **Rules set for this effort, named on every run (1.51.0, with Stationkeeper 4.268.0).** When the linked effort changes a standard rule on the app's Rules page (a value, a switch, or a fixed rule set aside as the customer asks), every Word tool names those rules, each with the standard it departs from, before its result: first in its message, and at the top of its report. Rules in Use lists them first, with a Set for effort column. With no effort linked, or none set, nothing changes.
- **Rules in Use (1.45.0, with Stationkeeper 4.246.0).** The app's Rules page (Writing and Look tabs) now goes to Word with the effort's data, and the Global Standards workbook has a Rules tab. **Rules in Use**, in Technical Edit, lists each rule with its value, whether it is on and where its value came from, and says which set it read (the linked effort, or the workbook). Fix Capitals and the other technical edit tools follow a rule turned off on the Rules page before the older style sheet switch, and when the rule is off they say where to turn it on (Stationkeeper: Rules, Writing).
- **Technical Edit (1.43.0, with Stationkeeper 4.229.0).** A new menu category for technical editing to Chicago style, with the app's one rule list. Typography Sweep, Typed Lists Finder and Banned Phrases Review move into it. **Technical Edit Lists** reports what the tools read: the effort's Style terms, Known words, Edit rules (on or off), Keep together list and Proper nouns, which the app's Style Sheet page writes into the effort's data, or, with no effort linked, the Global Standards workbook's sheets of the same names. **Keep Together** is a window that lists the places a line could break where it should not, in groups: Numbers and units (10 kg), Initials (E. B.), Enumerators ((a) item), Ellipses (. . .), Numbered parts (Section L.4, Figure 3, Vol. II), Acronyms with a space or slash, Document names and the Keep together list. Each group opens to its places with page and Show; nothing is ticked at the start; **Join** makes the ticked places' spaces non-breaking (a slash gets a no-width non-break after it) as plain edits, not tracked, and one Ctrl+Z puts them back. **Fix Capitals** finds a capital mid-sentence on an ordinary word that is not a proper noun, acronym or numbered part (Section L.4 keeps its capital; "the Section" does not), lists them and asks, then makes them lower case as tracked changes with a comment naming the rule; headings, captions, contents and tables are left out, and so are names of several capitalized words and a word the document always capitalizes (three times or more, never in lower case). It is the same rule as the app's Capitals check, and the effort's style sheet can turn it off. **Make Lower Case Here** does one word or the selection; **Add as a Proper Noun** puts the word on the effort's list (`proper_nouns_word.json` in its Stationkeeper Data folder; the app takes it in). Both are on the right-click with the Stationkeeper Ribbon.
- **Remove Shapes from Headers and Footers (1.42.0, M-HS).** A Layout tool beside the Header and Footer Map. A window beside the document lists the shapes in the headers and footers in five groups, each a tick with its count and where it is: **Pictures**, **Watermarks** (Word's own text or picture watermark, and WordArt), **Text boxes**, **Drawn shapes and lines** (a group or drawing canvas is one item) and **Charts and objects**. **Items** opens a group to one row per shape (kind, where, name, size, first words) with its own tick, and **Show** takes the document to it and leaves the window open; a header no page shows (first page or even pages turned off) says so. A shape holding a page number, date or other field is a line of its own, left unticked. Choose **Whole document** (each linked header is cleaned once, at its source) or **This section** (the cursor's; a header or footer linked to the section before is unlinked first, so earlier sections keep theirs, and later sections linked to it follow it, as Word does). **Remove** takes the ticked shapes from the open document and says what it removed and kept; one Ctrl+Z puts them all back. Nothing changes until Remove. Picture bullets and script anchors are never touched.
- **Each header counts its own shapes (1.42.0, D36).** The Header and Footer Map's "(N floating object(s))" and Replace Headers and Footers' comparisons counted every header's and footer's floating objects in the document (Word's HeaderFooter.Shapes holds them all). Each header and footer now counts only its own.
- **Not a term here and Add to exclusion list on selected text (1.37.0, with Stationkeeper 4.201.0).** Select words and right-click (with the Stationkeeper Ribbon): **Not a term here** (This place only, This effort) for a real term not used as one here, and **Add to exclusion list** (This effort, Every effort) for the scan's mistake, never a term. Both are in the menu too (Acronyms), where a question asks which. Not a term here goes to `not_here_word.json` in the effort's `Stationkeeper Data` folder, which the app takes in when Acronyms next opens (This place only is matched by its sentence); it never goes on an exclusion list. Add to exclusion list writes the row straight into the workbook: the Exclusion List tab of the effort's `<effort>_Effort_Record.xlsx`, or `Exclusion Lists.xlsx` beside the chosen Global Standards workbook, on the tab the app's rule picks (one word Word spells right goes to Terminology, anything else to Acronyms, Abbreviations, Units). A workbook open in Excel is left alone and Word says so.
- **First Use, a window beside the document, with one set of answers shared with the app (1.36.0).** First Use (Acronyms) goes through the first-use problems Stationkeeper 4.197.0 found in this volume, in reading order, while you keep working in the document: "3 of 14", the acronym and its meaning, what is wrong, the words around it, the change and its answer so far. **Fix** makes the change now as a tracked change; **Leave as it is** keeps it; **Back** and **Next** move (Next checks the place again: text that changed says so and is left); **Fix all answered Fix** makes the ones answered Fix in the app or here. Your answers go to `first_use_word.json` beside the app's `first_use_fixes.json` (now format 2, every finding with its answer); the app reads them back and the later answer wins, and a fix made here shows in the app as Fixed in Word. The type-a-number box is gone; First Use takes the place of Apply First-Use Fixes in the menu. Nothing is saved: save the document yourself.
- **Acronym Quick Check counts first use as the app does (1.35.0).** First use in running text is counted from the first Heading 1 (a paragraph at outline level 1); a Heading 1 over the table of contents is passed over, and with no Heading 1 the count starts at the top. The cover and title pages before it, the table of contents and table of figures, captions (the Caption style or Word's figure numbering), titles, subtitles, headings and tables never hold a first use; a term there still counts as a use. The report says where it counted from. This matches Stationkeeper 4.194.0's Acronyms > First use. Apply First-Use Fixes is unchanged: it finds each fix by its words.
- **New Workbook names a workbook the way the app does (1.34.0).** An effort's new workbook is `<effort>_Effort_Standards.xlsx` and a program's `<program>_Program_Standards.xlsx`, joined with underscores, as the Stationkeeper app names them from 4.184.0 (his rule of 2026-12-11: a file that starts with an effort's name is that effort's). The team's is still `Global Standards.xlsx`. The tools find a workbook by the one you choose and its Read me tab, not by its name, so a workbook under the older name with spaces is read the same; Add a Read Me Tab and the name check know both. The app renames an older workbook once when its effort opens.
- **New Workbook and Add a Read Me Tab (1.25.0).** New Workbook makes a blank Global Standards, Effort Standards or Program Standards workbook with a Read me tab and every tab of the one layout, each with all its columns and no rows, under the plain column names. Stationkeeper 4.57.0 or later reads those names; an older Stationkeeper misreads them, so update the app on a PC before it opens such a workbook. Add a Read Me Tab gives an older workbook the tab that says what it is and changes nothing else.
- **This effort's standards:** optional. The app writes an effort's own values to `<effort name> Effort Formatting.xlsx`: only what the effort changes. Choose it and its values are laid over the Global Standards: where the effort sets a value it wins, a blank cell keeps the Global value, a row only the effort has is added. **Clear** goes back to the Global Standards alone. Rows the effort sets for one volume are not used, because a document does not say which volume it is. Every report names both workbooks.

Below them, **the effort's folder** link (Link the effort's folder...) is a third, separate thing: the folder the app saves an effort to, with the data it publishes there, used by the macros marked as needing the effort's folder.

**The menu's size (1.13.1).** The menu opens compact (500 by 600 points; it was 672 wide). Drag any edge or corner to resize it: the list, the description and the buttons follow, and the size is kept for the next time on that PC. The Category column in the list shows once the menu is wide enough.

**The look.** The menu, the admin and the Deck Media List open with a navy band carrying the Stationkeeper satellite and the form's name, an amber line under it, a light page, and navy main buttons (Run, Save to template, Rename). The satellite is also in each window's title bar. The pictures are stored inside the forms (`frmSKBrand` for the menu and admin, `frmSKWBrand` for the tools), so nothing extra goes on a PC. Windows keeps its own title bar color and list highlight, and message boxes stay Windows' standard ones.

**Which menu the tab opens (1.15.0).** The tab holds no menu. Each template carries its own copy, at the version last installed into it, and the tab opens the copy in the template your document is based on. When that copy is older than the release the tab came with, the tab says so once, names the version and the file, and says how to update it: open the new kit, run `StationkeeperMacrosInstall`, then `StationkeeperToolsInstall`, and pick that template.

**The ribbon tab (optional).** `Stationkeeper Ribbon.dotm` adds a **Stationkeeper** tab after View, with **Macro menu**, **Admin** and **About and removal**. Its buttons open the menu and admin of the template your document is based on; it holds no other code.

- **Add it:** keep `Stationkeeper Ribbon.dotm` beside the kit, open the kit, and run `StationkeeperRibbonInstall` (in the kit's menu as **Add the Stationkeeper Tab to Word's Ribbon**). It copies the add-in into Word's Startup folder (File > Options > Advanced > File Locations > Startup), so Word loads it every time it starts. By hand: copy the file into that folder and restart Word.
- **Turn it off for now:** File > Options > Add-ins > Manage: **Templates** > Go, and untick `Stationkeeper Ribbon.dotm` (Developer > Word Add-ins opens the same list). Tick it again to bring the tab back.
- **Remove it:** run `StationkeeperRibbonRemove` from the kit (**Remove the Stationkeeper Tab from Word's Ribbon**), or close Word and delete `Stationkeeper Ribbon.dotm` from the Startup folder.
- **SCIF or locked-down PCs:** don't install it. Nothing else depends on it; the menu still opens from View > Macros, Alt+Shift+M or the Add-ins tab button.

## First time in a template (the admin)

1. Open the template itself (File > Open the .dotm).
2. View > Macros > `StationkeeperMacrosAdmin` > Run.
3. On **Macros**, the list has three columns: the macro, **In menu** (Shown, Hidden, Not set, or Macro gone) and **Description** (Written or Missing). **Show** narrows the list: **All visible** (everything not hidden), **Stationkeeper** (made for Stationkeeper), **Hidden**, **Description missing**, and **Other** (not made for Stationkeeper). **Category** narrows it further to one of your categories, so **Stationkeeper** plus a category shows just those tools. Tests and the code health check are on **Bulk tools**. Pick each macro and fill in Title, Description, Category, Keywords, **What this macro affects** and **Does this change the document?** Tick **Show in the menu** for the ones people should see. **Use code comment** copies the comment above the macro into the description.
4. **Bulk tools** work on the whole list at once: **Fill blank descriptions from code comments**, **Show every described macro in the menu**, **Remove macros that are gone**, export and import for Excel, and **Read macros from .bas files**. Each button has a sentence beside it saying what it does.
5. Faster for many macros: keep a **primary list** (see below).
6. **Categories** sets your own categories and their order.
7. **Add from a template** copies whole modules of macros in from another template (Word's Organizer): **Pick a template...** lists its modules with their kind, how many macros, which macros, and whether a module of that name is already here. Tick modules and **Copy the ticked modules in**. A module already here is left alone unless you tick **Replace**; the kit's own modules are never copied. A dated backup of this template comes first, the new macros join the list described from the other template's catalog when it has one, and **Save** keeps them. The same tab opens from `AddMacrosFromTemplate` (View > Macros).
8. **Settings** sets the menu title, the default sort, two ways to open the menu (**Alt+Shift+M** and a button on the **Add-ins** tab), and **where backups go**.
9. Tick **Ready to save**, then **Save to template**. The first time, the admin asks where backups should go (a folder beside the template is suggested). You can change it on **Settings**. Save stays off until there is a change and the box is ticked. Each save makes a dated backup of the template first, adds a line to **History**, and clears the tick.

## Using the menu

Run `StationkeeperMacros` (or press Alt+Shift+M, or use the Add-ins tab button) in any document based on the template.

- Type to search. The list narrows with every letter and says where each match came from (title, keywords, what it affects, category, description).
- Up and Down move, Enter runs, Esc closes.
- **One Ctrl+Z undoes a whole macro.** Each run is one step on Word's Undo list, named "Stationkeeper: <title>".
- **The menu checks what a macro needs first.** A macro set to work on a selection, a table at the cursor or a list at the cursor will not run until that is true, and the menu says what to do.
- Pins, Most used and Recent belong to each person on their own PC and are never saved in the template.

### Three kinds of macro

The menu is a general macro menu. Each macro is one of three kinds (the admin's **Stationkeeper** box; the Stationkeeper Tools come filled in):

| Kind | Badge | What Run does |
|---|---|---|
| Not related | none | Runs. Your own macros, and general tools such as Fit All Tables. |
| Built for Stationkeeper | ◇ SK | Runs on its own. If no effort folder is linked, it asks first: "This is built for Stationkeeper but is still functional. Would you like to run it?" with **Run it**, **Link the effort's folder...**, **Cancel** and **Don't ask again**. |
| Needs the effort's folder | ◆ SK | Runs only when the linked effort has the data it needs (the effort rules, template or dictionary). If not, it says "This macro is used with the Stationkeeper application. Please point to your effort's folder.", names the files it needs and where Stationkeeper writes them, says what is wrong right now, and offers **Point to the effort's folder...**. A macro marked before 1.28.0 as "Needs Stationkeeper data" keeps its mark and works the same. |

**Show** filters the list: All macros, Stationkeeper (made for Stationkeeper), and Other (not made for Stationkeeper). **Category** narrows it to one of your categories (the admin's order first), so you can see, for example, just the Stationkeeper tools in Tables.

### The Stationkeeper link

The strip under the list shows **the effort's folder**, with **Link the effort's folder...** (or **Change...**), **Check now** and **Unlink** (the same words as the app since 1.28.0: decisions 253 and 254).

- **One folder pick.** Pick the effort's folder that Stationkeeper saves to, or the `Stationkeeper Data` folder inside it; either way the strip names the effort's folder (1.28.0). It can be a local folder or a synced SharePoint or OneDrive folder. Each person links once on their own PC, and the link works for every template.
- **Read fresh every time.** The menu reads the folder each time it opens, before each run, and on **Check now**. A save in Stationkeeper, or a colleague's save once OneDrive has synced it, shows up on the next run, with no reopening.
- **What the strip says:** Not linked; Folder missing; No data yet; Incomplete (Stationkeeper is mid-save or OneDrive is mid-sync, so try again in a minute); Current; Aging (not saved in Stationkeeper for 24 hours); Stale (72 hours). Each effort sets its own warning times.
- **Read only.** The macros never write to the effort folder; Stationkeeper is the only writer. The file layout is in the effort data contract (project doc `stationkeeper-effort-data-contract-v1.md`).
- **The tools read the effort's rules first (1.0.0).** Once linked, the tools that are built for Stationkeeper use the effort's rules, then the standards workbook for anything the effort does not set, then their own defaults:
  - A list the effort sets (banned phrases, placeholders, allowed styles, table types, fonts, acronyms and the rest) replaces that sheet of the workbook, even when the effort's list is empty.
  - Settings come over one at a time; a setting the effort leaves out (or sets to null) comes from the workbook.
  - The effort's template becomes StyleSource (Import Global Styles), and its dictionary becomes the Dictionaries list (Load Global Dictionaries).
  - Every report says where its rules came from: "Rules: effort <name> rev <n>, then <workbook>".
- **A local copy keeps working when the folder can't.** Each complete new revision is copied to this person's profile (`%LOCALAPPDATA%\Stationkeeper Tools\Effort cache`), one effort only. While Stationkeeper is mid-save, OneDrive is mid-sync, or the folder is out of reach, the tools use the last complete copy and say so on the report. Unlink, or linking another folder, removes the copy.
- **SharePoint and OneDrive checks (1.1.0).** The strip warns when:
  - the effort folder is synced but not set to **Always keep on this device**, so it would not work offline;
  - a file in `Stationkeeper Data` is online-only right now (it names the file);
  - OneDrive kept conflicting copies (`rules-PCNAME.json`, `manifest (1).json`) because two PCs saved the effort at once. The real files are still the ones used.
- **The link comes to you (1.1.0).** When the document you opened the menu from sits inside an effort folder (that folder or one above it holds `Stationkeeper Data`) and the menu reads another effort or none, the strip offers it: "This document is in Effort B, but the menu reads Effort A. Switch?" with **Use this folder**. Nothing changes until you click it.
- **Your own macros that need effort data** can call `SK_EffortFile("rules")` (or `"template"`, `"dictionary"`): it returns the file to read now (the live file, else the last complete copy), or "" when there is none. The template is always a local copy (`%LOCALAPPDATA%\Stationkeeper Tools\Attach`, one folder per effort and revision), so a document attached to it never holds Stationkeeper's own file open (1.2.0).

## The primary list: update many macros at once

Keep one list with the latest titles, categories, descriptions and the rest, and update any template from it in one step.

1. **Bulk tools > Export the list to Excel** makes a workbook (sheet "Macros") with one row per macro. Say Yes to use it as the primary list, or move it somewhere shared first (OneDrive or SharePoint) and choose it on **Settings > Choose the primary list**.
2. Edit the list in Excel. Add rows for macros other templates have: rows for macros a template doesn't contain are skipped and listed, so one list can serve many templates.
3. **Bulk tools > Update from the primary list** shows what will change (how many titles, categories, descriptions and so on, which rows were skipped, which macros aren't on the list) and changes nothing until you say Yes. Then tick **Ready to save** and save.

**Update from a list file** does the same from any file: Excel (.xlsx, .xlsm, .xls), CSV or **JSON**. A Word file is refused as a list (1.9.1).

| Column | Notes |
|---|---|
| Macro | Required. `Module.Macro`, or just the macro name if no other module has one with the same name. |
| Title, Category, Description, Keywords | Text. A new category is added to the category list. |
| What it affects | Comma-separated. "Affects" also works. |
| Works on | For example Selection, Table at the cursor, Whole document. |
| Does it change the document | For example Yes; No, it only reports. |
| Show in menu | Yes or No (also True/False, 1/0). |

- **Blank cells leave values as they are.** Clear a value in the admin itself.
- Other columns (Status, Test, your own notes) are ignored. In Excel the sheet named "Macros" is read (otherwise the first sheet), and the header can sit below a title row.
- In Word, the first table whose first row has a Macro column is read (keep it a simple table, no merged cells).
- JSON: a list of objects, or `{"macros": [ ... ]}`, with the same names as keys (`"Show in menu": true` works).

## Testing macros

- **Test column** in the admin's list: Passed, Failed or Not tested (on this PC). **Show > Test failed / Not tested** lists them.
- **Test this macro** (Macros tab) runs it on a scratch document made from the template, or on a fresh copy of a sample document you pick (**Bulk tools > Choose a test document**). Your real files and the sample are never changed.
- **Test every macro** (Bulk tools) runs them one after another. Macros whose code saves, closes or deletes files, or ends Word, are skipped (test them one at a time).
- If a macro hits an error it doesn't handle, Word shows its own error dialog: click **End**. That macro is then marked **Failed**. The same happens when a macro from the menu stops with an error.
- **Check the code health** (Bulk tools) runs nothing. It finds missing reference libraries (the usual cause of "works on my PC, not hers") and notes risky lines in each macro: saves, closes or deletes files; a fixed file path; Word alerts or screen updating switched off and never back on; On Error Resume Next (a test can't see errors the macro hides); a Stop line. To check the code compiles, use Debug > Compile in the VBA editor.
- Limit: a test shows the macro runs without an error. It doesn't check the result is right.

## Stationkeeper Tools (0.4.0 and later; 90 tools in 1.25.0)

Checking and fixing tools for Word documents, PowerPoint decks and Excel workbooks, in the same kit. They work on their own (View > Macros) and need nothing from the Stationkeeper app. With the menu installed, they show up in it already described.

**Add them:** open the kit, View > Macros > `StationkeeperToolsInstall`, pick the template. That copies seventeen modules and three forms (`SKW_Lib`, `SKW_Setup`, `SKW_Fields`, `SKW_Review`, `SKW_Styles`, `SKW_Tables`, `SKW_Layout`, `SKW_Captions`, `SKW_Lists`, `SKW_Acronyms`, `SKW_Text`, `SKW_Output`, `SKW_Utils`, `SKP_Deck`, `SKP_Fix`, `SKP_Tidy`, `frmSKPMedia`, `frmSKWBrand`, `SKX_Book`). Running it again updates them; `StationkeeperToolsRemove` takes them out. Or import the files in `Import files/Stationkeeper Tools/`. Open the template once afterwards: the menu lists the tools with titles, descriptions and categories. Save once in the admin to keep that in the catalog.

**Team rules live in one Excel workbook, or come from the linked Stationkeeper effort (see The Stationkeeper link).** `MakeStandardsWorkbook` makes one with starting values (allowed styles, table types, placeholders, settings, plus sheets later tools use) and opens it to fill in. Each person runs `ChooseStandardsWorkbook` once per template to point the tools at the shared copy. Without a workbook the tools use sensible defaults and say so on every report.

### Quick tools (1.10.0; one source in 1.11.0)

Fast fixes for tables and captions. **Every value comes from the Stationkeeper app's Global Standards workbook and from nowhere else.** With no workbook chosen, or a sheet missing, a tool says so and changes nothing. (1.10.0 and 1.10.1 kept their own "quick values" on the PC. That was a second source of truth and is gone.)

| Tool | What it does | Changes the document? |
|---|---|---|
| Quick Table Format (Table at Cursor) | Header row style, body rows style, cell margins | Yes, one Ctrl+Z |
| Quick Table Format (All Tables) | The same as a report for every table, then the fix in a copy | No, report; the fix works on a copy |
| Quick Caption Format (Caption at Cursor) | The caption's paragraph style, what follows the number, the style's tab stops and indents, and the action caption's character style | Yes, one Ctrl+Z |
| Quick Caption Format (All Captions) | Every caption shown as title and action caption, then the fix in a copy | No, report; the fix works on a copy |
| Caption Numbering Check | Every caption's field codes against the Captions sheet, then the repair in a copy | No, report; the fix works on a copy |
| Fix Caption Number (Caption at Cursor) | Repairs one caption's number; makes a typed number fields | Yes, one Ctrl+Z |

**What to fill in the workbook**

| Sheet | Row | Column | Used for |
|---|---|---|---|
| Table looks | `header` | Tag style | The header row's paragraph style |
| Table looks | `body` | Tag style | The body rows' paragraph style |
| Table looks | `keep` (a row you add) | Recognize (a column you add) | Styles left alone in body rows, separated by `;` |
| Table types | the first row | Cell margins: top, bottom, left, right | Cell margins, in points |
| Captions | one row per label and part (Table body, Table appendix, Figure body, Figure appendix) | Label | The word the caption starts with |
| Captions | | Style | The caption's paragraph style |
| Captions | | After number | What sits between the number and the title: `tab`, `period_tab`, `period_space`, `colon_space` |
| Captions | | Chapter level | The heading level whose number leads the caption number. Blank: counted straight through |
| Captions | | Separator | Between the heading number and the count, such as `-` |
| Captions | | Identifier | What the caption counts as (the SEQ name) |
| Captions | | **Action style** (a column you add) | The action caption's character style |
| Settings | `caption_abbreviations` (optional, a row you add) | Value | Periods that do not end a title, separated by `;`. Without it a built-in list is used (U.S., vs., No. and others) |

- Only **Approved** rows count. The app keeps the columns and rows you add and never sends them to Word.
- **The header row** is row 2 when row 1 holds a caption number field, else row 1. A caption row is left alone.
- **The action caption** starts at the first period followed by a space in the caption's title. The period goes with the action caption, so a list of tables or figures built from the title shows no period before its dot leader. A period after an abbreviation, after single letters, or before a lower-case word does not count. A caption with no period has no action caption. A caption that ends in a period with nothing after it is reported and not changed.
- **A caption follows the row for its label and the heading level its number takes.** A caption under a level-7 appendix heading follows the appendix row. A caption with no heading number follows the body row.
- **What the numbering check finds:** a typed number, a number counted under the wrong name, a missing heading number, a wrong separator, a count that does not restart under its heading, a heading number or restart where the row says counted straight through, and the cross-references that point at a caption the fix would change.
- **What it leaves alone and names:** a caption that takes its heading number from a level the sheet has no row for, or from a style by name, and a number that repeats the one before it (`\c`).
- **Tab stops and indents come from the caption style.** A caption in its style whose tab stops or indents were set by hand takes the style's.
- The repair changes field codes only. Caption text is not touched. In the copy, numbers, cross-references and lists of tables and figures are updated.
- Quick Table Format sets only the header row, body rows and cell margins. Apply Table Roles sets every role, fill and edge from the same workbook, and makes a missing Tag style.
- With an effort linked, reports say the values are the Global Standards and the effort may differ.
- Captions in text boxes, headers and footers are not read. Cell margins are set on the table; a cell with margins of its own keeps them.

### Headers and footers by page size (1.12.0)

Headers and footers belong to sections, and so do page size and orientation. These two tools work on every section of one page size and orientation together.

| Tool | What it does | Changes the document? |
|---|---|---|
| Header and Footer Map | Every section: the page it starts on, its page size and orientation, what its header and footer hold, whether each follows the section before, different first page and odd-even, and where page numbers restart | No, report |
| Remove Shapes from Headers and Footers | (1.42.0) A window that lists the shapes in the headers and footers in five groups that open to each shape, with Show; tick and Remove, for the whole document or this section. Shapes holding a page number stay unless ticked | Yes; one Ctrl+Z puts them back |
| Replace Headers and Footers (by Page Size) | Gives every section of one page size and orientation the same header and footer. It asks which page size, where the new ones come from (the section the cursor is in, or a Quick Part by name), and whether to replace the header, the footer or both. It reports first, then works on a copy | No, report; the fix works on a copy |

- **Pagination is protected.** No section break is added, removed or moved. No section's page number settings (restart, start at, format) are touched.
- **Neighbours are protected.** A section of another page size whose header or footer follows a section about to change is unlinked first, so it keeps what it shows now. The report lists each one.
- **Proof.** The copy's page count and the page each section starts on are read before and after. The result says "Pagination is as it was", or gives both readings when a taller header or footer moved text.
- **From the section at the cursor:** the main header and footer are copied, and the first-page and even-page ones where both the source and the target section use them.
- **From a Quick Part:** the main header or footer is filled. First-page and even-page ones are left as they are, and the report says so. The Quick Part is found by name in the templates Word has loaded.
- A floating object in the source header (a text box, a picture set to float) that does not carry over is named in the result.
- The source section itself is not changed.

### Capture into the Global Standards workbook (1.17.0)

The Stationkeeper app reads its Global Standards workbook again whenever the file changes. These tools write rows to it in the app's own shape, so what you capture in Word reaches the app.

| Tool | What it writes | How |
|---|---|---|
| Capture Styles to the Global Standards | The document's styles that the **Styles** sheet lacks | Added as **Draft** rows. The app holds a Draft: it reaches no template until you approve it in the app. A style already on the sheet is never changed |
| Capture Banned Phrase | The selected words, or a phrase you type, on the **Phrases** sheet | Banned or Avoid, with what to use instead and why. A phrase already there is left as it is |
| Capture Heading Numbering | The document's numbering for Heading 1 to 9 on the **Heading numbering** sheet | A report of what differs first. Writing changes the rows that differ and keeps each row's status, so an Approved row changes the standard for everyone |

The rules every write keeps:
- **Report first, write on a yes.**
- **Nothing is removed.** Rows are added or changed, never taken out.
- **Only columns the workbook has are filled.** A style's other values go in the row's Other Word settings, where the app reads them.
- **Not while Excel has the workbook open.** The tool says so and writes nothing.
- **A dated copy first**, in `%LOCALAPPDATA%\Stationkeeper Macros\Workbook backups`.
- The app gives a new row its ID and stamps Changed when it reads the workbook.

**Banned Phrases Review** now reads the Phrases sheet first. The app's "Use instead" is advice, so those phrases are flagged with a comment and not replaced.

Not captured yet, and why: **acronyms** (the app syncs its acronym file whole, and when both sides changed the newer file replaces the other, so a macro writing to it could lose the app's own changes); **Quick Parts** (they live in Word files, and the app's Bring in parts reads them); **page numbering by part** (not in the workbook).

### Remap Style by what each paragraph is (1.14.0, a window since 1.15.0)

**The window (1.15.0).** Remap Style opens a window; nothing is typed.

1. **Style to change:** a list of the styles the document's text is in. It starts on the style at the cursor.
2. **The rows:** each kind of paragraph in that style, with its count and how many carry formatting by hand: not in a list; bulleted or numbered by hand, with its level; in a table; typed bullet.
3. **Becomes:** beside each row, a list of the paragraph styles the document uses. Tick **All Word styles** to add Word's built-in styles it has not used yet (Body Text, for one). A bulleted or numbered row starts on the list style the Global Standards give its level; pick another for this run, or pick one where the workbook has none. A row left on "(leave alone)" is not changed.
4. **Formatting applied by hand:** keep all, keep emphasis only, or clear.
5. **Apply to:** the whole document, or the selected paragraphs only. The window stays open, so you can select text in the document and apply again.
6. **Apply.** Each Apply is one Ctrl+Z. **Report...** makes the full report and changes nothing.

Picks are for the run and are stored nowhere.

Remap Style reads every paragraph in the style you name before it changes anything, so one style can go to several.

| The paragraph is | It becomes |
|---|---|
| Not in a list | The style you give (leave it blank to leave these alone) |
| Bulleted or numbered by hand | The **Style** of the approved row for that kind and **Level** on the Global Standards' **List numbering** sheet. The list style's own bullet replaces the one applied by hand. With no such row, or a style the document lacks, it is left alone: a bullet is never lost |
| In a table | Left alone, unless you apply that one row |
| Led by a typed bullet | Left alone, and listed |

- **Report first.** One numbered row per style and kind: how many paragraphs, how many carry formatting by hand, what they become, and why any are left alone.
- **Apply** every row, one row by its number, or only the selected paragraphs. Each run is one Ctrl+Z, so a document can be changed a step at a time.
- **Formatting by hand**, chosen per run: keep all of it; keep emphasis only (bold, italic, underline, strikethrough, superscript, subscript, color, highlight) while fonts, sizes, indents and spacing take the style's; or clear it.
- **List Paragraph.** Word usually moves text to List Paragraph when someone bullets it from Normal. Changing Normal alone, the report says how many places are in List Paragraph; name it as a second style in the same run.
- Several styles can be named in one run. A character style changes as before: its text takes the other style.
- The tools' own Style map sheet is no longer read. The list styles come from the Global Standards workbook; the style for plain paragraphs is asked for and not stored.

### Chapter numbers in page numbers (1.13.0)

One action sets every section's page numbers to include the chapter number (1-3) or to leave it out (3).

| Tool | What it does | Changes the document? |
|---|---|---|
| Page Numbers: Chapter Numbers On or Off | Asks: include the chapter number, or leave it out. Reports every section's page numbers now and what would change, then sets every section in a copy | No, report; the fix works on a copy |

- **One source.** The chapter's heading level and the separator come from the Global Standards workbook: the Captions sheet's Chapter level and Separator on the approved body row, the same values that number captions (Table 1-2). The on or off choice is made at run time and is not stored anywhere.
- With no workbook chosen, or captions without a chapter level, the tool asks for the heading level and the separator.
- **Three settings only.** On each section: include the chapter number, the chapter's heading level, the separator. Restart, start at and number format stay. What the footers hold is not touched.
- **It refuses with the reason** when the chapter heading level is not numbered in the document. Word makes a page's chapter number from a numbered heading.
- **Proof.** The copy's page count and the page each section starts on are read before and after.
- The app's templates write the same Word setting through the template's Numbering pick. Run this tool to match a document to that pick; it does not change the pick.

### Page numbers restart at each chapter, or continue (1.13.0)

| Tool | What it does | Changes the document? |
|---|---|---|
| Page Numbers: Restart at Each Chapter or Continue | Asks: start at 1 at each chapter, or continue through the whole document. Reports every section's numbering now and what would change, then sets the sections in a copy | No, report; the fix works on a copy |

- **Start at 1 at each chapter.** A chapter starts where a section's first line with text is the chapter heading (the Captions sheet's Chapter level, else Heading 1). That section restarts at 1. Every other section continues, so a landscape page inside a chapter keeps the chapter's count. A first section before any chapter (a cover, front matter) is left alone.
- **Continue.** Every section after the first continues from the one before. The first section is left alone: it sets where the numbers start.
- **Two settings only.** Restart and start at. Number format, chapter numbers and what the footers hold are not touched.
- With no section opening with the chapter heading, the restart is refused with the reason.
- The same proof: page count and each section's first page, before and after.

### Choosing a workbook kept in OneDrive or SharePoint (1.11.0)

The menu's **Global Standards...** button (bottom row) runs Choose Standards Workbook. The link strip above it is for an effort's data folder and does not take a workbook.

Word's file picker names such a file by its web address. Choose Standards Workbook now finds the same file in the synced folder on this PC and uses that. It asks nothing of the network. A workbook that is not synced to the PC is refused with the reason, and the workbook already in use stays. A workbook that cannot be read is refused with Excel's reason.

### One workbook with the Stationkeeper app (1.9.0, Global Standards in 1.9.1)

Point the tools at the app's **Global Standards.xlsx** (`ChooseStandardsWorkbook`; it was Company Standards.xlsx before app 4.31.0) and the table tools read it directly. No second workbook.

With an effort linked (1.9.1), the looks and the table types still come from the Global Standards workbook: the app keeps an effort's own set of standards and does not publish it to the macros yet. Every table report says so on its first lines: these are the Global Standards and the effort may differ. With no Table looks sheet in the workbook, the built-in roles are used (alignment and bold only), and a table cannot be marked assigned.

| App sheet | What the tools take from it |
|---|---|
| Table looks | One look per row role: caption, header, header2, subhead, body, subtotal, total, note. Font, size, bold, italic, color, alignment, vertical alignment, spacing, indents, fill, every edge, the Tag style, and Repeat. |
| Table types | Cell margins per side (points), width, the table's place on the page, the roles a type uses, and its overrides. |
| Settings | Named values the other sheets point to with `=name`. |

- Only **Approved** rows count.
- A **Tag style** the document lacks is made from its look, so no style has to be made by hand.
- A table's type is the first type unless its Alt Text says `type=` with the type's Name or its label.
- The app keeps columns you add and never sends them to Word. The tools read these, and nothing else reads them: a **Recognize** column on Table looks (how many header rows, the words that start a total or subtotal row, the most words in a short cell), a **Tab stops** column, and looks named **number**, **short** and **keep**. Without a number or short look, those cells take the body look.
- Every report names the workbook and when it was last changed.
- The tools' own Table roles sheet (1.8.0) and Apply Team Table Type are retired in 1.9.1. One place holds a table's look: the app's workbook.

### Assigned tables (1.9.0)

A row's role is the paragraph style on it: the role's Tag style. That one fact makes a table easy to fix, review and keep right.

- **Assign:** `Assign Table Role (Selected Rows)` sets the rows in the selection to Header, Header 2, Subhead, Body, Subtotal, Total, Note or Caption, and styles them.
- **Fix:** `Table Roles Check` (a copy of the whole document) or `Apply Table Roles (Table at Cursor)` reads each row's role and applies its look.
- **Review:** `Show Table Roles` opens Word's Draft view with the style area, so every row's style name shows at the left. Run it again to go back.
- The first fix of a table suggests its roles from what it can see, then marks the table **assigned** with a hidden bookmark (`_SKA...`). The mark is not in the Alt Text, so accessibility text stays as it was.
- An assigned table is read from its styles and never guessed again: a row set by hand stays set. A row with no role is read as body and named in the report.
- In a table that is not assigned yet, a header, subhead, subtotal, total, note or caption style someone already set wins over a guess.
- **Suggest again** (the last choice in Assign Table Role) forgets a table's roles and reads it afresh.
- A table can be assigned only when the roles have styles: the Global Standards' Tag styles.

### The progress window (1.8.1)

A tool that runs longer than a moment shows a small window: the tool's name, the item it is on (Paragraph 1,200 of 9,400), a bar, the percent done, the time it has run and the time left. The same line goes on Word's status bar.

- The time left appears after four seconds, once there is a pace to go by.
- A set (Delivery Check, Styles and Fonts Check, Pagination Check, Deck Delivery Check, Book Check) names the check it is on and shows the percent of the whole set.
- A step with no count (opening a copy, saving) shows a full amber bar.
- The window has no buttons. Closing it hides it and does not stop the tool.
- Word gets a turn every second and a half, so its window no longer says Not Responding during a long run.

### The reports folder (1.8.1)

A report opens as a new document. Choose a folder once (the menu's **Reports folder...** button, the admin's Settings page, or the tool `Choose Reports Folder`) and every report is also saved there as it is made: `<report> - <document> - <date time>.docx`. The setting is per PC and is shared by the menu and the tools. Choose again and answer No to stop.

### Delete Unused Styles (1.8.1)

Clears the Styles pane down to what the document uses. It reports first, then asks. Unused custom styles are deleted, pass after pass, so a style goes once the style based on it is gone. Word does not delete built-in styles, so an unused built-in style that shows in the pane is hidden until it is used. Kept: styles in use, styles they depend on, the team's styles (Allowed styles list, StylePrefix), Normal and Heading 1 to 9. One Ctrl+Z undoes it.

### Table roles (1.8.0)

`Table Roles Check` reads every table and gives each row a role and each cell a kind, then offers to style every table in a copy. `Apply Table Roles (Table at Cursor)` does one table in place (one Ctrl+Z undoes it).

| Role | Recognized by | Built-in format |
|---|---|---|
| Caption row | Row 1 holds a caption number field (SEQ) | Left as it is. Text and field codes are never changed. |
| Header row | The row after the caption row, or row 1 | Centered both ways, bold. Repeats on each page (with the caption row: Word repeats heading rows only from row 1 down). |
| Divider row | One merged cell across the table | Left, centered vertically, bold |
| Total row | First cell starts with Total, Subtotal or Grand Total | Bold; its number cells stay right aligned |
| Number cell | Digits with $ , . % ( ) + -, or a dash | Right, centered vertically |
| Short text cell | 1 to 3 words | Centered both ways |
| Long text cell | Everything else | Top left |

- The built-in formats above apply when the workbook has no Table looks sheet. With the app's workbook, each role takes its look from Table looks. **Tab stops** (inches, left tabs) and a **figure caption** look are read from the same sheet (see One workbook above).
- A table's Alt Text (Table Properties) can hold `skip` (leave the table alone) or `type=Name` (use that table type).
- The report's Look at column names anything the tool was unsure of: a row with text in its first cell only (when the Divider role recognizes `first cell only`), a caption row with no number field, a table inside a table.

| Tool | What it does | Changes the document? |
|---|---|---|
| Update Field Codes (Fix Numbers in 1.66.0; Safe Update All Fields is part of it from 1.67.0) | Updates every field in every part (body, headers, footers, notes, text boxes), then contents and figure tables. On the effort's template it also makes typed caption numbers real, puts caption and page numbers to Formatting and repairs lost references. What it could not fix is listed. Fields that pull in outside files (LINK, INCLUDETEXT, INCLUDEPICTURE) are kept as they are. Track changes is paused for the update and put back. | Yes, one Ctrl+Z |
| Find Broken References | Cross-references to bookmarks that are gone, fields showing Error!, internal links that go nowhere, included files that are missing | No, report |
| Field Code Report | Every field: type, code, result, where, page, locked | No, report |
| Pre-Delivery Leftovers | Comments, tracked changes, hidden text, highlighting, placeholders (TBD, XXX, [insert...), broken cross-references (1.74.0), author and company saved in the file | No, report |
| Delivery Check | Category Before delivery (1.7.0). Runs 15 document checks in one go and makes one report: a summary table (Check, Result, Findings), then each check's part. The 15: Leftovers, Broken references, Tables of contents, Styles, Fonts, Direct formatting, Tables, Captions, Keep with next, Breaks and spacing, Page limits, Graphics, Typed lists, Acronyms, Typography. Banned Phrases Review is not part of it (it has its own review flow) | No, report |
| Style Inspector | The paragraph and character style at the cursor and anything formatted by hand on top; several paragraphs make a report | No |
| Styles and Fonts Check | One report with two parts. Styles: styles in use that are not on the team list, required styles that are missing (without a list: custom styles). Fonts: every font used, flagging ones not on the Fonts sheet | No, report |
| Direct Formatting Report | Paragraphs whose font or spacing was set by hand. Bold, italic, superscript and subscript count as emphasis (setting `KeepOnClear`). In tables only font and size are checked, since table styles set the rest | No, report |
| Clear Direct Formatting (Selection) | Clears hand formatting in the selection; keeps emphasis and list numbering | Yes, one Ctrl+Z |
| Table Standards Audit | Each table against the Global table types: repeating header row, rows breaking across pages, width, floating or nested tables, cell styles, a caption above or below | No, report |
| Section Map | Every section: first page, orientation, paper, margins, columns, how it starts, headers and footers linked or own, page number restarts | No, report |
| Banned Phrases Review | The team's banned phrases (Banned phrases sheet) in the selection or the whole body: replacements as tracked changes, a comment naming the rule on each | Yes, one Ctrl+Z |
| Caption Audit | Tables and figures without captions, typed caption numbers, wrong labels, captions on the wrong side (settings TableCaptionPosition, FigureCaptionPosition), repeated captions | No, report |
| Import Global Styles | Brings the style definitions in from the team template (setting StyleSource, else the attached template) and lists which changed | Yes, one Ctrl+Z |
| Remap Style | Changes a style to another by what each paragraph is (see below) | Yes, one Ctrl+Z |
| Add Rows to Table (1.18.0) | Click in a table. It says how many rows the table has and asks how many more you need, then adds them at the end or below the cursor's row. The new rows are empty and take the look of the row they follow | Yes, one Ctrl+Z |
| Style Cross-References (1.19.0) | Gives every cross-reference (a REF, PAGEREF or NOTEREF field) the team's cross-reference character style and sets each field to keep it when fields update (`\* CHARFORMAT` in place of `\* MERGEFORMAT`). The style's name comes from the Global Standards: a Settings row named `cross_reference_style`. Without one, you pick from the document's character styles by number. Reports first. Tables of contents and figures are left alone | Yes, one Ctrl+Z |
| Stationkeeper Admins (1.20.0) | Not a tool. The three Capture tools change the Global Standards, so they are for Stationkeeper Admins. The list is a sheet of the Global Standards workbook named **Stationkeeper Admins**, with one column, **Name**. A person on it sees the Capture tools; anyone else gets the same menu without them, and a Capture tool run another way says "You are not listed as a Stationkeeper Admin" and writes nothing. A name matches the Windows user name or Word's user name (File > Options > General), ignoring case. With no such sheet, the Capture tools show for everyone and the menu's Global Standards line says "no admin list yet". It is a shared way of working, not a lock | Nothing to undo |
| Check This Workbook (1.22.0) | Asks for a standards workbook and says what is wrong with it in plain words. It reads what the workbook says it is: the line **This workbook is** on its **Read me** tab (Global Standards, Effort Standards or Program Standards), with **It belongs to** beside it. Then each tab: a tab the tools know, an older tab of the macros' own workbook, or a tab of your own (kept, never read). For a list it names a first row without column names, a missing Name column, rows with no Name, a Name used twice, a Status that is not Approved, Draft or Retired, and merged cells, each with its tab and row. An older workbook from the app (an About tab, no Read me) is said to be one and is still read. The workbook is only read. The same tool is to be in the Stationkeeper app under the same name | No, report |
| New Workbook (1.25.0) | Asks for the kind (Global Standards, Effort Standards, Program Standards), the name and a folder, and makes a blank workbook there: **Global Standards.xlsx**, or the name followed by **_Effort_Standards.xlsx** or **_Program_Standards.xlsx** (1.34.0; with spaces before). The Read me tab is first, with **This workbook is** in A1 and the kind in B1 (a drop-down), **It belongs to** in A2 and the name in B2, then the text both tools use. After it come Settings, Styles, Fonts allowed, Table looks, Table types, Heading numbering, List numbering, Captions, Page setups, Page numbering, Templates, Theme, Phrases, Placeholders, Ignore, Style map, Quick Parts and Pages; a Global Standards workbook also has Stationkeeper Admins, an effort's or a program's has Page limits and a Volume column after Name. Every tab has all its columns and no rows. The ID column is out of sight, the less used columns are folded (the plus signs above the columns open them), and switches and agreed choices carry a drop-down. It never writes over a file. No format number is stated yet. The app's own tabs (Fields, Authors, Compliance words, Piece types, Document types, Suggestion rules, Columns) are not made: the app adds what it needs. |
| Add a Read Me Tab (1.25.0) | Asks for a workbook and adds a Read me tab as its first tab, with the same two lines and text, so the workbook says what it is. The kind is taken from the file's name (Global Standards, Effort Standards, Effort Formatting, Program Standards, with spaces or underscores) or asked for. Nothing else in the workbook is changed, and its About tab stays. A workbook that already says what it is is left alone; a Read me tab with other words in its first two rows is left alone and the message says what to type. The workbook must be closed in Excel. |
| Pagination Check | One report with two parts. Keep with next: headings and captions above tables that can be stranded at a page bottom, long kept chains. Breaks and spacing: manual page and column breaks, empty paragraphs used as spacing, line breaks ending paragraphs, body text starting a new page | No, report |
| Typed Lists Finder | Paragraphs starting with a typed bullet or number instead of a real list | No, report |
| TOC Check | Headings missing from the contents, entries whose heading changed, page numbers out of date | No, report |
| Acronym Quick Check (text only) | Acronyms in the typed text: uses, first use in running text (1.35.0: from the first Heading 1; not tables, headings, captions, titles or the table of contents), spelled out there as "Words (ACR)" or not, team meaning from the Acronyms sheet or the Stationkeeper app's export (setting AcronymList). Pictures are not scanned and the report says so; the app does the full check | No, report |
| First Use (was Apply First-Use Fixes) | (1.36.0, with Stationkeeper 4.197.0; 1.33.0 to 1.35.0 applied the app's Fix answers only) A window beside the document that goes through the first-use problems the Stationkeeper app found in this volume (Acronyms > First use), in reading order: Fix (now, as a tracked change), Leave as it is, Back, Next, Fix all answered Fix. The app writes every finding with its answer to `first_use_fixes.json` in the effort's `Stationkeeper Data` folder (format 2; a format 1 file is still read, its fixes taken as answered Fix); the window writes its answers to `first_use_word.json` beside it and never the app's file; the later answer wins. It looks for the file from the document's folder up, then in the linked effort; it takes the volume whose draft is this file, else the only one, else you pick it on the window. Every edit is found before it changes; text that changed since the app's check is left and says so, and when a first use cannot be found the rest of that acronym's fix is not made, so it is never left not spelled out. A change already made counts as done. Each fix is one Ctrl+Z. With no answers from the app it says so and offers Acronym Quick Check (text only). The app never edits the draft. | Yes |
| Typography Sweep | Double spaces, space before punctuation, straight quotes, double or spaced hyphens, three dots, spaces at paragraph ends | No, report |
| Show Choices on Purpose (1.57.0) | A comment by Stationkeeper on each place marked On Purpose in the app, with the reason | Comments only |
| Take Out Stationkeeper's Comments (1.57.0) | Every comment by Stationkeeper; comments by people stay | Comments only |
| Load Global Dictionaries | Adds the dictionaries on the Dictionaries sheet to Word on this PC | Word settings only |
| Page Limit Counter | Pages per top-level part and in total against the Page limits sheet and PageLimitTotal | No, report |
| Fit to Page Limit (1.56.0) | A window: the volume's count against its limit, sizes and spacing to tighten for the whole volume with an Undo for each, where else space is going with Show, and sections against their page budgets | Only when Tighten Ticked is pressed |
| Graphics Audit | Pictures, charts and shapes: inline or floating, size, too wide, scaled up, no alt text, missing linked file | No, report |
| Metadata Clean Copy | Saves "<name> - clean.docx" ("- clean (2)" when there is one) beside the document without author, company, template path, variables, Stationkeeper's hidden tags and personal details | No, saves a copy |
| PDF with Bookmarks | Saves a tagged PDF with heading bookmarks, without file details | No, saves a PDF |
| Unlink Fields (Selection) / Lock or Unlock Fields (Selection) | Unlink Fields turns the fields in the selection to plain text (contents and indexes are never unlinked). Lock or Unlock Fields locks the fields in the selection; when every field there is already locked, it unlocks them | Yes, one Ctrl+Z |
| Convert to Global List | Selected typed bullets and numbers become the team list styles (BulletStyle, NumberStyle); the typed markers go | Yes, one Ctrl+Z |
| Fit All Tables | Tables wider than the margins fit the page width (or only those in the selection) | Yes, one Ctrl+Z |
| Go to Next Finding | Selects the next finding of the last report in the document it checked | View only |
| Install Tool Shortcuts | Ctrl+Alt+Shift+N, U, C, R and L for the most used tools, leaving keys already in use alone | Template |
| Insert Acronym List | An Acronym and Definition table at the cursor, A to Z, from the team meanings (only those used, unless AcronymListUsedOnly is No) | Yes, one Ctrl+Z |
| Reset Paragraph to Style | The paragraph at the cursor or the selected ones back to their style, emphasis included | Yes, one Ctrl+Z |

**PowerPoint (0.8.0).** These check the deck open in PowerPoint. They never start PowerPoint or open a file on their own, and their reports open in Word.

**A check offers its fix (1.7.0).** After the report opens, a message shows the result and asks "Fix a copy now? The report stays open." **Yes** runs the fix on a copy saved beside the deck ("<name> - fixed <date> <time>.pptx"); the open deck is never changed. The offer appears only when the check found something its fix can put right. The fixes are no longer separate menu entries: each is reached from its check.

| Tool | What it does | Changes the deck? |
|---|---|---|
| Deck Leftovers | Speaker notes, comments, hidden slides, placeholder text | No, report |
| Deck Banned Phrases | Banned phrases in slides and notes, with replacements. When it finds any, it offers to fix a copy: replaces banned phrases that have a replacement (a capital at the start of a sentence is kept), and adds a comment on each changed slide listing what changed. Phrases with no replacement are flagged in the comment | No, report; the fix goes to a copy |
| Deck Acronym Check (text only) | Acronyms, first slide, spelled out or not, team meaning. When it finds any, it offers to fix a copy: spells out each team acronym at its first use in body text ("Request for Proposal (RFP)"), with a comment on each changed slide. Titles stay short; acronyms used only in titles are listed | No, report; the fix goes to a copy |
| Deck Font Audit | Fonts used, flagged against the Fonts sheet. When it finds any, it offers to fix a copy: text in fonts not on the Fonts sheet goes back to the theme's heading or body font (and its East Asian and complex script slots), when the theme's font is on the list (1.73.0) | No, report; the fix goes to a copy |
| Deck Small Text | Text under DeckMinFontSize (10 pt) | No, report |
| Deck Alt Text Audit | Graphics without alt text, or with only a file's name (Decorative ones pass) | No, report |
| Deck Off-Slide Objects | Shapes partly or wholly off the slide | No, report |
| Deck Titles Check | Slides without a title, slides sharing one | No, report |
| Deck Empty Placeholders | Empty placeholders left on slides | No, report |
| Deck Delivery Check | (1.7.0) Runs all 21 deck checks in one go and makes one report: Leftovers, Banned phrases, Acronyms, Fonts, Small text, Alt text, Off-slide shapes, Titles, Empty placeholders, Template, Overlaps, Slide numbers, Marking, Text overflow, Layout drift, Pictures, Colors, Language, Links, Table style, Slide limit | No, report |
| Deck Delivery Copy | "<name> - delivery.pptx" without notes, comments, hidden slides or personal details | No, saves a copy |

**PowerPoint fixes (1.4.0).** The team template is the `DeckTemplate` setting (a .potx or .pptx on the Settings sheet). Without it, the master most slides use stands in. Fixes never touch the open deck: they save "<name> - fixed <date> <time>.pptx" next to it and open that, with a report of every change.

| Tool | What it does | Changes the deck? |
|---|---|---|
| Deck Technical Edit Window | (1.72.0) One window for writing and format on every slide and in the speaker notes; see above. All fixes go into one copy, with a comment on each slide whose words changed and an Excel list of every change | No, one edited copy |
| Deck Media List | A window listing every picture, icon, video, audio clip, chart, SmartArt and embedded or linked object, by slide, with its name and alt text. Filter by kind, "No alt text" or "Default names"; find; rename (names stay unique on a slide); suggest a name from the alt text; name every "Picture 3" from its alt text at once; go to it in PowerPoint | Names only, in the open deck (save it in PowerPoint) |
| Deck Template Check | Every master and layout: the template's, pasted-in copies ("1_Title and Content"), foreign masters from other decks, unused ones, template layouts gone missing. When it finds any, it offers to fix a copy, with three answers. **Yes** moves each slide on a copy or foreign layout onto the template layout with the same name (or the same placeholders), then deletes the layouts and masters no slide uses. **No** only deletes layouts no slide uses that are not in the template, and masters no slide uses; template layouts stay. **Cancel** changes nothing | No, report; the fix goes to a copy |
| Deck Overlap Check | Slide shapes sitting on the template's slide number, footer, date, title area, markings (CUI, Proprietary...) or master graphics such as a logo. High for number, footer and markings. Also saves a copy with each overlap outlined in red | No, report and a marked copy |
| Deck Slide Number Check | Slides with no number, layouts with no number placeholder, numbers typed as text, numbers moved or restyled, numbering that does not start at 1. When it finds any, it offers to fix a copy: puts the number placeholder back on masters and layouts, turns numbers on (off on title slides), removes typed numbers, puts each number where the layout has it in its font | No, report; the fix goes to a copy |

Settings for the slide numbers: `DeckFirstSlideNumber` (1) and `DeckNumberTitleSlide` (No). Hidden slides count but need no number.

**PowerPoint tidy-up (1.5.0).** Same rule: checks change nothing, fixes save a copy. New settings: `DeckFooterText`, `DeckMarking`, `DeckLanguage` (en-US), `DeckTableStyle`, `DeckExtraColors`. A linked Stationkeeper effort can set them too. `DeliveryCheckSkip` (1.7.0, blank by default) lists checks the delivery checks leave out (see Delivery checks).

| Tool | What it does | Changes the deck? |
|---|---|---|
| Deck Marking Check | Slides without the team footer (`DeckFooterText`) or the marking (`DeckMarking`, such as CUI) in their text, footer, layout or master. Hidden slides count. When it finds any, it offers to fix a copy: puts the footer placeholder back on masters and layouts and shows the team footer on every slide | No, report; the fix goes to a copy |
| Deck Text Overflow Check | Text running past the bottom of its box or off the slide; tables running off the slide | No, report |
| Deck Layout Drift Check | Titles and other placeholders moved, resized or restyled away from their layout. When it finds any, it offers to fix a copy: moves and resizes them back; titles back to the layout's font and size | No, report; the fix goes to a copy |
| Deck Picture Check | Stretched pictures, pictures enlarged past 150 percent, cropped pictures whose cut-off parts still travel in the file. Measured on a scratch copy. When it finds stretched pictures, it offers to fix a copy: gives them their own shape back, fitted inside the box they had. Only stretched pictures are fixed | No, report; the fix goes to a copy |
| Deck Color Check | Fill, line and text colors that are not theme colors (or `DeckExtraColors`), with the nearest theme color | No, report |
| Deck Language Check | Text marked with a proofing language other than `DeckLanguage`. When it finds any, it offers to fix a copy: marks all text (slides, notes, masters, layouts, SmartArt) and the deck default with the team language | No, report; the fix goes to a copy |
| Deck Links Check | Linked pictures, objects and media, hyperlinks and embedded objects: missing files, links into one computer or someone's own folders, embedded files carrying their data | No, report |
| Deck Table Style Check | Tables not in the team style (`DeckTableStyle`) and tables with no header row. When it finds any, it offers to fix a copy: applies the team table style to every table | No, report; the fix goes to a copy |

**Excel (0.9.0).** These check the workbook open in Excel (the active one, or the only one open). They never start Excel or open a file on their own, and their reports open in Word. On very large sheets they read the first 20,000 text cells of each sheet.

| Tool | What it does | Changes the workbook? |
|---|---|---|
| Book Check | (1.7.0) One report with eleven parts: formula errors (cells showing #DIV/0!, #N/A, #REF!, #VALUE! and the rest, with the formula), broken names (defined names that point at #REF!, at nothing, or at another file), external links (other workbooks this one links to, and the cells that use them), hidden content (hidden and very hidden sheets, hidden rows and columns, hidden names), leftovers (notes, comments and placeholder text such as TBD, XXX, [insert), banned phrases (in cell text, with replacements), acronyms (text only: first cell, spelled out or not, team meaning), fonts (flagged against the Fonts sheet) merged cells (they break sorting, filtering and screen readers), formula slips (a number typed over a formula, a formula that reads an empty place) and rows against the form (when the customer's form is open too) | No, report |
| Book Delivery Copy | "<name> - delivery.xlsx" without notes, comments, links to other workbooks (kept as values) or personal details. Hidden sheets stay; Book Check lists them | No, saves a copy |

How they behave:
- **Reports** open as a new Word document with one table and the standards used at the top. They change nothing in your document, not even its Undo list (the report is written as a web page and opened, so Word edits nothing while making it).
- **Fixes** are one step on Undo, named "Stationkeeper: ...".
- **Co-authored files:** on a SharePoint or OneDrive file with AutoSave on, the fixes do not run (to protect co-authors' edits); the reports still do.
- **Test every macro** in the admin runs the report tools quietly and closes their reports; the setup tools wait for a person.

## Delivery checks (1.7.0)

Three tools run every check in one go, so one run before delivery covers the whole file:

- **Delivery Check** (Word): 15 document checks.
- **Deck Delivery Check** (PowerPoint): all 21 deck checks.
- **Book Check** (Excel): eleven workbook checks.

Each makes one report: a summary table (Check, Result, Findings) at the top, then one part per check. They change nothing. Banned Phrases Review is not part of Delivery Check, because it has its own review flow.

**Leave checks out:** `DeliveryCheckSkip` on the standards workbook's Settings sheet (blank by default) lists checks the three delivery checks leave out, by their name in the report, separated by semicolons, for example "Colors; Typography; Merged cells". The summary table shows a left-out check as "Left out (DeliveryCheckSkip)". New standards workbooks come with the row; add it by hand to an older one if you want it.

## "Trust access to the VBA project object model"

Word blocks a template from reading its own code unless this setting is on (File > Options > Trust Center > Trust Center Settings > Macro Settings). It is off by default.

- **The menu never needs it.** It runs from the saved catalog.
- **The admin is best with it on, for the person running the admin only.** With it on, the admin lists every macro live, reads code comments, and spots macros that were added, moved or removed.
- **Without it,** the admin says so, opens on **Bulk tools**, and offers **Read macros from .bas files**: export your module(s) from the VBA editor (right-click > Export File) and pick the file(s).

## What counts as a macro

A `Public Sub` (or plain `Sub`) with no arguments, in a standard module. These are left out: `Private` subs, Functions, subs that take arguments, AutoOpen and the other Auto macros, modules marked `Option Private Module`, and the kit itself (`SK_*`, `frmSK*`). That is the same rule Word uses for its Macros list.

## Where things are kept

- **The catalog** (titles, descriptions, categories, keywords, what it affects, show or hide, history): a hidden XML part inside the template, namespace `urn:stationkeeper:macros:1`. Changing it never touches code, so a code signature stays valid.
- **Backups, a readable copy of the catalog, and Excel exports:** the folder each person chooses the first time they save or export (kept in their Windows profile, for every template).
- **Each person's pins, counts and preferences:** their Windows profile (`HKCU\Software\VB and VBA Program Settings\Stationkeeper Macros`).
- **The Stationkeeper link** (the effort folder): their Windows profile (`...\Stationkeeper Tools\Link`), one per person per PC.
- **The local copy of the linked effort's data:** `%LOCALAPPDATA%\Stationkeeper Tools\Effort cache`, on that PC only, one effort, removed on Unlink.

## Build and test (developers)

Needs Windows, Word, and "Trust access to the VBA project object model" on.

```powershell
powershell -ExecutionPolicy Bypass -File build.ps1   # makes build\ (kit + import files), compiles first
powershell -ExecutionPolicy Bypass -File test.ps1    # 246 checks on a sample template; changes no settings
```

`test.ps1` builds a sample template with all of its macros in one module (plus one in a second module), installs the kit, and checks scan, catalog save and reload, menu search, admin, CSV round trip, the shortcut and button, use from a document based on the template, macros that move between modules, updating the kit, and the no-access path; then installs the tools and runs each one on a document built with one of every defect. See `TESTING.md` for the checks run by hand.

## Layout

```
src/            SK_Macros.bas (engine + entry macros), SK_Install.bas (kit only),
                frmSKMenu.code.vba, frmSKAdmin.code.vba (forms build their controls in code)
src/tools/      SKW_*.bas: Stationkeeper Tools (SKW_Lib is the shared plumbing)
test/           sample macros and the self-test module
tools/          wordjob.ps1 (runs one hidden Word and always closes it), watch.ps1 (reads stuck dialogs)
build.ps1, test.ps1
```

## Next

- PowerPoint, next: a deck-wide fix-everything run (template, fonts, numbers, footer, language, table style in one copy), notes checks, and the effort's own deck template from the linked Stationkeeper effort.
- Shared findings with the Stationkeeper app; both directions (a hand-filled setup workbook the app imports).

- Library mode: add or remove whole macro modules from a master Macro Library template, and export one macro family as its own small template.
- Load Nicholas's ProposalEngine macros as `SKM_` modules with their catalog filled.
- Stationkeeper app: show "Macros in this template" in the template library.
