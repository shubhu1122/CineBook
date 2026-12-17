from pathlib import Path
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.shared import Inches, Mm, Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


BASE = Path(r"C:\Users\Abhijit\Downloads\CineBook")
DOCS = BASE / "docs"
ASSETS = DOCS / "report-assets"
OUTPUT = DOCS / "CineBook_Project_Report.docx"

doc = Document()
section = doc.sections[0]
section.page_width = Mm(210)
section.page_height = Mm(297)
section.top_margin = Mm(15)
section.bottom_margin = Mm(22)
section.left_margin = Mm(30)
section.right_margin = Mm(20)
section.header_distance = Mm(3)
section.footer_distance = Mm(10)

styles = doc.styles
normal = styles["Normal"]
normal.font.name = "Times New Roman"
normal.font.size = Pt(12)
normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
normal.paragraph_format.line_spacing = 1.5
normal.paragraph_format.space_after = Pt(6)

for name in ("Title", "Subtitle", "Heading 1", "Heading 2", "Heading 3"):
    style = styles[name]
    style.font.name = "Times New Roman"
    style._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")

styles["Heading 1"].font.size = Pt(14)
styles["Heading 1"].font.bold = True
styles["Heading 1"].paragraph_format.space_before = Pt(12)
styles["Heading 1"].paragraph_format.space_after = Pt(8)

styles["Heading 2"].font.size = Pt(12)
styles["Heading 2"].font.bold = True
styles["Heading 2"].paragraph_format.space_before = Pt(10)
styles["Heading 2"].paragraph_format.space_after = Pt(5)

styles["Heading 3"].font.size = Pt(12)
styles["Heading 3"].font.bold = True
styles["Heading 3"].paragraph_format.space_before = Pt(8)
styles["Heading 3"].paragraph_format.space_after = Pt(4)


def set_repeat_table_header(row):
    trPr = row._tr.get_or_add_trPr()
    tblHeader = OxmlElement("w:tblHeader")
    tblHeader.set(qn("w:val"), "true")
    trPr.append(tblHeader)


def set_cell_shading(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tcPr.append(shd)


def set_cell_text(cell, text, bold=False):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.line_spacing = 1.0
    r = p.add_run(str(text))
    r.bold = bold
    r.font.name = "Times New Roman"
    r.font.size = Pt(10)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def add_table(headers, rows, widths=None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    hdr = table.rows[0]
    set_repeat_table_header(hdr)
    for i, header in enumerate(headers):
        set_cell_text(hdr.cells[i], header, True)
        set_cell_shading(hdr.cells[i], "E6EBF4")
    for row in rows:
        cells = table.add_row().cells
        for i, value in enumerate(row):
            set_cell_text(cells[i], value)
    if widths:
        for row in table.rows:
            for i, width in enumerate(widths):
                row.cells[i].width = Mm(width)
    doc.add_paragraph()
    return table


def add_heading(text, level=1):
    p = doc.add_heading(text, level=level)
    p.paragraph_format.keep_with_next = True
    return p


def add_para(text="", bold=False, italic=False, align=None):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    r = p.add_run(text)
    r.bold = bold
    r.italic = italic
    r.font.name = "Times New Roman"
    r.font.size = Pt(12)
    return p


def add_bullet(text):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(3)
    p.add_run(text)
    return p


def add_number(text):
    p = doc.add_paragraph(style="List Number")
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(3)
    p.add_run(text)
    return p


def add_page_break():
    doc.add_page_break()


def add_figure(image_name, caption, width=6.25):
    image_path = ASSETS / image_name
    if not image_path.exists():
        return
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_together = True
    run = p.add_run()
    run.add_picture(str(image_path), width=Inches(width))
    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.keep_together = True
    rr = cap.add_run(caption)
    rr.italic = True
    rr.font.size = Pt(10)


def add_page_number(paragraph):
    run = paragraph.add_run()
    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = " PAGE "
    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "end")
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)


def add_footer(section):
    footer = section.footer
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("CineBook Project Report  |  ")
    r.font.name = "Times New Roman"
    r.font.size = Pt(9)
    add_page_number(p)


for sec in doc.sections:
    add_footer(sec)

# Cover page
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(38)
r = p.add_run("BHARATI VIDYAPEETH (DEEMED TO BE UNIVERSITY), PUNE")
r.bold = True
r.font.size = Pt(16)
r.font.name = "Times New Roman"

add_para("CENTRE FOR DISTANCE AND ONLINE EDUCATION (CDOE)", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_para("SCHOOL OF ONLINE EDUCATION", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_para("")
add_para("PROJECT REPORT", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_para("ON", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
p = add_para("\"CineBook: Online Movie Ticket Booking System\"", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
p.runs[0].font.size = Pt(20)
p.runs[0].font.color.rgb = RGBColor(141, 29, 43)

add_para("")
add_para("Submitted in Partial Fulfilment of the Requirements for the Award of Degree of", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_para("Bachelor of Computer Applications (Online Mode)", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_para("Academic Year 2025–2026", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_para("")
add_para("Submitted by", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_para("[Student Name]", align=WD_ALIGN_PARAGRAPH.CENTER)
add_para("PRN No.: [Enter PRN]", align=WD_ALIGN_PARAGRAPH.CENTER)
add_para("")
add_para("Guided by", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
add_para("[Project Guide Name]", align=WD_ALIGN_PARAGRAPH.CENTER)

add_page_break()
add_heading("Declaration", 1).alignment = WD_ALIGN_PARAGRAPH.CENTER
add_para("The project report entitled “CineBook: Online Movie Ticket Booking System”, submitted to Bharati Vidyapeeth (Deemed to be University), Centre for Distance and Online Education, School of Online Education, Pune, in partial fulfilment of the requirements for the award of the degree of BCA (Online Mode), is an original work carried out by me under the guidance of [Project Guide Name]. The matter embodied in this project is a genuine work done by me to the best of my knowledge and belief and has not been submitted before, neither to this University nor to any other University for the fulfilment of the requirement of any course of study.")
add_para("")
add_para("Signature (scan and paste): ______________________________")
add_para("Name of the Student: [Student Name]")
add_para("PRN No.: [Enter PRN]")
add_para("Date: ____________________")

add_page_break()
add_heading("Acknowledgement", 1).alignment = WD_ALIGN_PARAGRAPH.CENTER
add_para("Apart from my efforts, the successful completion of this project depends on the guidance and encouragement of many others. I take this opportunity to express my gratitude to the people who have been instrumental in completing this project.")
add_para("I am gratefully indebted to my project guide, [Project Guide Name], for sincere guidance, valuable suggestions and support throughout the project.")
add_para("I also thank the Centre for Distance and Online Education, Pune, and the School of Online Education for providing me with the opportunity to undertake this Minor Project-I.")
add_para("")
add_para("Signature (scan and paste): ______________________________")
add_para("Name of the Student: [Student Name]")
add_para("PRN No.: [Enter PRN]")

add_page_break()
add_heading("Abstract", 1).alignment = WD_ALIGN_PARAGRAPH.CENTER
add_para("CineBook is a responsive, client-side movie-ticket booking web application developed using HTML5, CSS3 and JavaScript. The system presents an automatically changing featured-movie hero slider, a movie catalogue containing ten recent films, pagination showing eight movies per page, and a complete demo booking workflow.")
add_para("A visitor can select a movie, choose a show date and time, select seats from a five-row, eight-seat-per-row layout, review an automatically calculated ₹150-per-seat total, choose a simulated payment method and receive a printable e-ticket. Browser localStorage carries movie and booking state between pages and records confirmed seats for a specific movie, date and show time.")
add_para("The updated interface uses a light, clear page background with white cards and panels, restrained red actions and green selection indicators. The application has no server, authentication system, live seat inventory or real payment gateway. It is an educational front-end prototype that demonstrates page design, DOM interaction, browser storage, responsive behavior and complete screen navigation.")
add_para("Keywords: movie ticket booking, HTML5, CSS3, JavaScript, localStorage, responsive web design, pagination, image slider.")

add_page_break()
add_heading("Table of Contents", 1)
toc_items = [
    ("Abstract", ""),
    ("Chapter 1: Introduction", ""),
    ("1.1 Introduction about Project", ""),
    ("1.2 Need of Computerization", ""),
    ("1.3 Proposed Software and Objectives", ""),
    ("1.4 Importance of the Work", ""),
    ("Chapter 2: System Analysis", ""),
    ("2.1 Feasibility Study", ""),
    ("2.2 Requirement Analysis", ""),
    ("2.3 Choice of Platform, Software and Hardware", ""),
    ("Chapter 3: System Design", ""),
    ("3.1 Design Methodology", ""),
    ("3.2 Database/Storage Design", ""),
    ("3.3 Screen Design", ""),
    ("3.4 Report/E-Ticket Design", ""),
    ("Chapter 4: Testing", ""),
    ("Chapter 5: Conclusion and References", ""),
]
for title, _ in toc_items:
    add_para(title)
add_para("Page numbers may be updated after final print formatting and guide approval.", italic=True)

# Chapter 1
add_page_break()
add_heading("CHAPTER 1: INTRODUCTION", 1)
add_heading("1.1 Introduction about Project", 2)
add_para("CineBook is a browser-based prototype for discovering movies and demonstrating the customer journey of an online ticket booking system. The home page opens with a full-width hero slider featuring three top movies: Superman, F1 and Jurassic World Rebirth. The slider changes every five seconds and also provides three manual navigation dots.")
add_para("Below the hero section, the “Choose your movie” catalogue contains ten current movies. It displays local poster images, titles and genres. Pagination limits the visible list to eight cards per page, so the first page contains eight movies and the second page contains the remaining two. Every card includes a “Book Now” button.")
add_para("Selecting a movie stores its identifier in localStorage and opens the seat page. The visitor chooses a show date and time, then selects seats in a 5 × 8 seat map. The selected-seat list and ₹150-per-seat total update immediately. After selecting at least one seat, the visitor proceeds to a simulated payment screen and then receives a printable confirmation ticket.")

add_heading("1.2 Need of Computerization of System", 2)
add_para("A computerized process presents the complete booking sequence in an organized, repeatable sequence. It replaces manual fare calculation with automatic totals, gives the visitor a visible seat map, preserves a clear booking summary and produces a standardized confirmation screen.")
add_para("For an educational project, browser-based computerization demonstrates a complete front-end workflow without requiring an operational cinema server. It allows students to model navigation, validation, event handling and persistence while clearly separating demo functionality from real ticketing and payment operations.")

add_heading("1.3 Proposed Software and Objectives", 2)
add_para("The proposed software is a static, responsive movie-ticket booking demonstration built with HTML, CSS and JavaScript.")
objectives = [
    "Display a responsive full-background hero slider containing three top movies.",
    "Present ten recent movie choices with local poster, title and genre information.",
    "Show eight movie cards per page using pagination.",
    "Guide the visitor through movie, show, seat, payment and confirmation stages.",
    "Calculate the total from the number of selected seats at ₹150 per seat.",
    "Represent available, selected and confirmed seats with clear visual states.",
    "Use localStorage to retain the selected movie, current booking and confirmed seats.",
    "Provide a printable e-ticket and clear navigation back to the home page.",
]
for item in objectives:
    add_bullet(item)

add_heading("1.4 Importance of the Work", 2)
add_para("CineBook combines semantic HTML, CSS layout and JavaScript logic in a multi-page application. The project demonstrates responsive design, client-side state management, DOM events, form controls, conditional validation and generated output. It also shows the difference between a front-end prototype and a production system that would require secure server-side booking, database transactions and a compliant payment provider.")

# Chapter 2
add_page_break()
add_heading("CHAPTER 2: SYSTEM ANALYSIS", 1)
add_heading("2.1 Feasibility Study of the Project", 2)
feasibility = [
    ("Technical", "Feasible using standard HTML5, CSS3 and JavaScript in modern browsers. No framework or application server is required."),
    ("Economic", "Low development cost because the interface uses browser-native technologies and local image assets."),
    ("Operational", "The visitor can follow the stages without training: browse, choose, select seats, confirm and print."),
    ("Schedule", "Suitable for an individual semester project because features are limited to static pages and browser storage."),
    ("Legal and privacy", "The prototype does not collect identity, card or bank information and does not send booking data to a server."),
]
add_table(["Feasibility Type", "Assessment"], feasibility, [38, 122])

add_heading("2.2 Requirement Analysis", 2)
add_heading("Problem Statement", 3)
add_para("Design and implement an understandable web interface that demonstrates movie browsing and online ticket booking using HTML, JavaScript and CSS, including a featured-movie slider, paginated catalogue, seat selection, fare calculation and confirmation.")
add_heading("Functional Requirements", 3)
requirements = [
    ("FR-01", "Display a hero slider with three featured movies and automatic/manual navigation."),
    ("FR-02", "Display ten movies with poster, title and genre; show eight cards on each pagination page."),
    ("FR-03", "Allow the visitor to select a movie and begin seat selection."),
    ("FR-04", "Validate that a movie has been selected before loading seat selection."),
    ("FR-05", "Allow date and show-time selection."),
    ("FR-06", "Display 40 seats and distinguish available, selected and booked states."),
    ("FR-07", "Update selected-seat labels and total dynamically."),
    ("FR-08", "Prevent payment navigation when no seat is selected."),
    ("FR-09", "Allow selection of a simulated UPI, debit-card, credit-card or cash payment method."),
    ("FR-10", "Generate a booking ID and display a printable confirmation ticket."),
    ("FR-11", "Record confirmed seats locally for the selected movie, date and show time."),
]
add_table(["ID", "Requirement"], requirements, [28, 132])

add_heading("Non-functional Requirements", 3)
for item in [
    "Usability: Use clear labels, visible states, concise instructions and consistent navigation.",
    "Compatibility: Use common browser features supported by current desktop and mobile browsers.",
    "Responsiveness: Reflow the catalogue and booking panels with CSS media queries.",
    "Performance: Use local assets and client-side logic with no application-server round trips.",
    "Persistence: Store demo state through localStorage for the active browser profile.",
    "Security: Clearly identify payment and reservation state as simulated; do not collect real credentials.",
]:
    add_bullet(item)

add_heading("2.3 Choice of Platform, Software and Hardware", 2)
add_heading("2.3.1 Software Used", 3)
for item in [
    "HTML5 — structure for the home, seat, payment and confirmation pages.",
    "CSS3 — light visual theme, movie grid, pagination, hero slider, responsive layouts and print styling.",
    "JavaScript — page initialization, slider timing, pagination, seat selection, calculations and localStorage.",
    "Modern web browser — rendering, JavaScript, Web Storage and print functionality.",
    "Visual Studio Code or another HTML/CSS/JavaScript editor — source editing.",
]:
    add_bullet(item)

add_heading("2.3.2 Hardware Used", 3)
add_para("Development and demonstration require a general-purpose computer or laptop with a modern browser, keyboard and pointing device. A 1366 × 768 or larger display is suitable for desktop layout evaluation. The responsive stylesheet also supports smartphones and tablets. No dedicated server hardware is required for local use.")

# Chapter 3
add_page_break()
add_heading("CHAPTER 3: SYSTEM DESIGN", 1)
add_heading("3.1 Design Methodology", 2)
add_para("CineBook uses a page-oriented architecture. index.html contains the hero, movie catalogue and pagination. seat.html, payment.html and confirmation.html represent the remaining stages. script.js contains shared page detection and logic, and style.css defines the responsive visual system.")
add_para("The user’s navigation begins with the featured slider or movie card, continues through the seat and payment pages, and ends at the confirmation ticket. The browser stores the active movie identifier and booking JSON objects. No server-side session or database is used.")

add_heading("Data Flow Diagram", 3)
add_para("The context DFD shows the moviegoer interacting with CineBook while browser storage records and supplies local booking data.")
add_figure("dfd.png", "Figure 3.1: Context-level data flow diagram.")

add_heading("Use Case Diagram", 3)
add_para("The primary actor is the moviegoer. The main use cases are browsing featured and paginated movies, selecting a show, choosing seats, reviewing the total, confirming a demo payment and printing the ticket.")
add_figure("usecase.png", "Figure 3.2: Moviegoer use-case diagram.")

add_heading("Menu and Navigation Design", 3)
navigation = [
    ("Home / Brand", "Returns to index.html."),
    ("Movies", "Anchors to the paginated Choose your movie section."),
    ("About", "Displays the CineBook project description."),
    ("Contact", "Moves to the footer contact information."),
    ("Movie slider", "Rotates every five seconds with three manual dots."),
    ("Movie pagination", "Shows eight cards per page and provides page and arrow controls."),
    ("Seat selection", "Provides date, show-time, seat map and live booking summary."),
    ("Payment", "Provides four simulated payment choices and booking summary."),
    ("Ticket", "Displays and prints the confirmed booking."),
]
add_table(["Navigation Item", "Purpose"], navigation, [38, 122])

add_heading("3.2 Database/Storage Design", 2)
add_para("CineBook has no relational database. Browser localStorage stores JSON strings and arrays for demonstration purposes. Its logical entities are Movie, Booking and ReservedSeatState.")
add_figure("erd.png", "Figure 3.3: Logical storage relationship diagram.")

storage = [
    ("cinebookMovieId", "String", "One of the ten movie keys", "Written at “Book Now”; read on the seat page."),
    ("cinebookBooking", "JSON object", "movieId, movieName, date, time, seats, total", "Written before payment; removed after confirmation."),
    ("cinebookLastBooking", "JSON object", "Booking fields plus paymentMethod and bookingId", "Written on confirmation; read by ticket page."),
    ("cinebookBooked_<id>_<date>_<time>", "JSON array", "Seat identifiers such as B3 and B4", "Read to mark booked seats; updated after confirmation."),
]
add_table(["Key", "Type", "Fields", "Lifecycle"], storage, [43, 25, 52, 40])

add_heading("Logical Data Dictionary", 3)
dictionary = [
    ("Movie", "movieId", "String", "Unique local identifier"),
    ("Movie", "name", "String", "Display title"),
    ("Movie", "genre", "String", "One or more genre labels"),
    ("Movie", "image", "String", "Local poster path"),
    ("Booking", "date", "String", "ISO show date"),
    ("Booking", "time", "String", "Selected show-time label"),
    ("Booking", "seats", "Array", "Seat identifiers"),
    ("Booking", "total", "Number", "Seats × ₹150"),
]
add_table(["Entity", "Attribute", "Type", "Description"], dictionary, [38, 32, 25, 65])

add_heading("3.3 Screen Design", 2)
add_para("The updated interface uses a light neutral background, white cards and panels, a soft gray section, red primary actions, green selected seats and dark readable text. The mobile layout reflows cards and booking panels for narrow screens.")
add_para("The illustrative example below uses Superman and seats B3 and B4 on 30 November 2026 at 10:00 AM. The amount is ₹300.")

add_figure("home-current.png", "Figure 3.4: Updated home screen with hero slider, light theme and paginated movie catalogue.", 6.25)
add_figure("seats-current.png", "Figure 3.5: Updated seat-selection screen showing Superman, B3 and B4 selected.", 6.25)
add_figure("payment-current.png", "Figure 3.6: Updated payment screen and booking summary.", 6.25)
add_figure("confirmation-current.png", "Figure 3.7: Updated confirmation ticket screen.", 6.25)

add_heading("Updated Movie Catalogue", 3)
movies = [
    ("Superman", "Action · Science Fiction"),
    ("F1", "Drama · Sports"),
    ("Jurassic World Rebirth", "Action · Adventure"),
    ("Mission: Impossible – The Final Reckoning", "Action · Thriller"),
    ("The Fantastic Four: First Steps", "Action · Adventure"),
    ("Sinners", "Horror · Thriller"),
    ("A Minecraft Movie", "Adventure · Comedy"),
    ("Lilo & Stitch", "Adventure · Family"),
    ("How to Train Your Dragon", "Fantasy · Adventure"),
    ("Thunderbolts*", "Action · Adventure"),
]
add_table(["Movie", "Genre"], movies, [90, 70])

add_heading("3.4 Report/E-Ticket Design", 2)
add_para("The printable e-ticket summarizes the generated booking ID, movie, date, show time, selected seats, payment label and total paid.")
ticket = [
    ("Movie", "Superman"),
    ("Booking ID", "Generated as CB-[timestamp]"),
    ("Date / show time", "30 Nov 2026 / 10:00 AM"),
    ("Seats", "B3, B4"),
    ("Payment", "UPI (simulated)"),
    ("Total", "₹300"),
]
add_table(["Ticket Field", "Illustrative Value"], ticket, [48, 112])

# Chapter 4
add_page_break()
add_heading("CHAPTER 4: TESTING", 1)
add_heading("4.1 Testing Methodology", 2)
add_para("Testing was completed as a manual browser-based functional walkthrough of the static application. A local HTTP server was used to run the home, seat, payment and confirmation pages. Observed items included the hero slider, pagination, page navigation, seat states, calculation, browser storage and confirmation output.")
add_para("Testing covered unit behavior, module behavior and system behavior. Automated test-framework, load-testing, cross-browser certification and security penetration testing were not included.")

add_heading("4.2 Unit Testing", 2)
unit_tests = [
    ("UT-01", "Hero slider", "Three slides rotate every five seconds and manual dots select a slide.", "Passed"),
    ("UT-02", "Movie pagination", "Ten cards are split into pages of eight and two.", "Passed"),
    ("UT-03", "Seat grid", "40 seats display in rows A–E and columns 1–8.", "Passed"),
    ("UT-04", "Seat selection", "Selecting B3 and B4 updates the summary and selected-seat labels.", "Passed"),
    ("UT-05", "Fare calculation", "Two selected seats calculate ₹300.", "Passed"),
    ("UT-06", "Empty selection", "No-seat continuation shows a validation alert.", "Passed"),
]
add_table(["Test ID", "Unit", "Expected Result", "Observed"], unit_tests, [24, 32, 88, 16])

add_heading("4.3 Module Testing", 2)
module_tests = [
    ("Home module", "Hero, ten-movie catalogue, pagination and navigation links.", "Passed"),
    ("Movie selection", "A “Book Now” button stores the movie key and opens seat selection.", "Passed"),
    ("Seat module", "Date/time controls, seat states, summary and validation.", "Passed"),
    ("Payment module", "Payment choices and booking summary display.", "Passed"),
    ("Confirmation module", "Generated ID, ticket fields and print/back actions display.", "Passed"),
    ("Storage module", "Booking JSON and booked-seat array persist in the browser.", "Passed"),
]
add_table(["Module", "Checks", "Result"], module_tests, [38, 112, 18])

add_heading("4.4 System Testing", 2)
add_para("An end-to-end browser test began on the updated home page, selected Superman, opened seat selection, selected seats B3 and B4, continued to payment and confirmed the booking. The result showed a ₹300 total, the generated booking ID, UPI as the demo payment method and the print-ticket action.")
add_para("After confirmation, returning to the same movie, date and show time marks the confirmed seats as unavailable for that browser profile. This test proves only single-browser local behavior. It does not prove centralized or concurrent ticket reservations.")

# Chapter 5
add_page_break()
add_heading("CHAPTER 5: CONCLUSION AND REFERENCES", 1)
add_heading("5.1 Conclusion", 2)
add_para("CineBook successfully demonstrates a modern, visually structured movie-ticket booking experience using HTML5, CSS3 and JavaScript. The final website includes a five-second three-movie hero slider, dedicated background images, clearly visible white booking text, a ten-movie light-theme catalogue, eight-movie pagination and a complete seat-to-ticket workflow.")
add_para("The project meets the educational requirements for a client-side web application. Browser storage carries the demonstration between pages and the confirmation and print features provide a complete visible output.")

add_heading("5.2 Limitations of System", 2)
for item in [
    "No server-side service or centralized database is included.",
    "Bookings and seat availability are local to one browser profile.",
    "Two devices can reserve the same seat because no concurrency control exists.",
    "Payment choices are simulations and no real transaction is processed.",
    "Movie information, prices and show times are fixed sample data.",
    "There is no authentication, cancellation, refund or booking-history system.",
    "The client-generated booking ID is not guaranteed unique across browsers.",
]:
    add_bullet(item)

add_heading("5.3 Future Scope for Modification", 2)
for item in [
    "Add a secure server and database for centralized movies, shows and bookings.",
    "Implement seat holds, transaction locking and cancellation.",
    "Integrate a compliant payment provider through server-side APIs.",
    "Add search, genre/location filters and administrator-managed schedules.",
    "Add user accounts, booking history, email notifications and password recovery.",
    "Expand automated browser testing and cross-device accessibility testing.",
]:
    add_bullet(item)

add_heading("5.4 References / Bibliography", 2)
references = [
    "CineBook source files: index.html, seat.html, payment.html, confirmation.html, script.js, style.css and assets in the images folder.",
    "MDN Web Docs, “Web Storage API,” https://developer.mozilla.org/en-US/docs/Web/API/Web_Storage_API. Accessed 30 November 2026.",
    "MDN Web Docs, “HTML: HyperText Markup Language,” https://developer.mozilla.org/en-US/docs/Web/HTML. Accessed 30 November 2026.",
    "MDN Web Docs, “CSS: Cascading Style Sheets,” https://developer.mozilla.org/en-US/docs/Web/CSS. Accessed 30 November 2026.",
    "ECMA International, “ECMAScript Language Specification,” https://tc39.es/ecma262/. Accessed 30 November 2026.",
    "Bharati Vidyapeeth (Deemed to be University), CDOE / SOE, “Guidelines for Students: BCA Sem-IV (CBCS 2023) Minor Project-I, Winter 2026 Examinations.”",
]
for i, ref in enumerate(references, 1):
    add_para(f"{i}. {ref}")

add_heading("Submission Note", 2)
add_para("Before final submission, replace [Student Name], [Enter PRN] and [Project Guide Name]. Verify the academic year and project title with the allotted guide, add scanned signatures and approval details, then submit the guide-reviewed final copy in PDF and/or DOCX format as required.")

# Keep headings and table rows together where practical
for p in doc.paragraphs:
    p.paragraph_format.widow_control = True

doc.save(OUTPUT)
print(OUTPUT)
