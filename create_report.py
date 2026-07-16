from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from datetime import datetime

def set_cell_border(cell, **kwargs):
    """Set cell border"""
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    
    # Check for existing borders and remove
    for border in tcPr.xpath('./w:tcBorders'):
        tcPr.remove(border)
    
    # Create new borders
    tcBorders = OxmlElement('w:tcBorders')
    for edge in ('top', 'left', 'bottom', 'right'):
        edge_el = OxmlElement(f'w:{edge}')
        edge_el.set(qn('w:val'), 'single')
        edge_el.set(qn('w:sz'), '4')
        edge_el.set(qn('w:space'), '0')
        edge_el.set(qn('w:color'), '000000')
        tcBorders.append(edge_el)
    tcPr.append(tcBorders)

def add_heading_with_style(doc, text, level=1):
    """Add heading with proper formatting"""
    heading = doc.add_heading(level=level)
    run = heading.add_run(text)
    
    if level == 1:
        run.font.size = Pt(16)
        run.font.bold = True
        run.font.name = 'Times New Roman'
        run.font.color.rgb = RGBColor(0, 0, 0)
        heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
    elif level == 2:
        run.font.size = Pt(14)
        run.font.bold = True
        run.font.name = 'Times New Roman'
        run.font.color.rgb = RGBColor(0, 0, 0)
        heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
    elif level == 3:
        run.font.size = Pt(12)
        run.font.bold = True
        run.font.name = 'Times New Roman'
        run.font.color.rgb = RGBColor(0, 0, 0)
        heading.alignment = WD_ALIGN_PARAGRAPH.LEFT
    
    # Add spacing after heading
    heading.paragraph_format.space_after = Pt(12)
    heading.paragraph_format.line_spacing = 1.5
    return heading

def add_paragraph_with_style(doc, text, bold=False, italic=False, alignment=None):
    """Add paragraph with proper formatting"""
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.size = Pt(12)
    run.font.name = 'Times New Roman'
    run.font.color.rgb = RGBColor(0, 0, 0)
    run.bold = bold
    run.italic = italic
    
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.space_before = Pt(0)
    
    if alignment:
        p.alignment = alignment
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    
    return p

def add_centered_paragraph(doc, text, bold=False, size=12):
    """Add centered paragraph"""
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.font.name = 'Times New Roman'
    run.font.color.rgb = RGBColor(0, 0, 0)
    run.bold = bold
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_after = Pt(6)
    return p

def create_report():
    # Create document
    doc = Document()
    
    # Set page margins (1 inch top/bottom, 1.25 left, 1.0 right)
    section = doc.sections[0]
    section.top_margin = Inches(1.0)
    section.bottom_margin = Inches(1.0)
    section.left_margin = Inches(1.25)
    section.right_margin = Inches(1.0)
    
    # Set default font
    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(12)
    
    # ============ COVER PAGE ============
    # Add blank lines for spacing
    for _ in range(3):
        doc.add_paragraph()
    
    add_centered_paragraph(doc, "SUMMER INTERNSHIP REPORT", bold=True, size=16)
    doc.add_paragraph()
    add_centered_paragraph(doc, "ON", bold=True, size=14)
    doc.add_paragraph()
    add_centered_paragraph(doc, "UI/UX Design of a Photographer Booking Website", bold=True, size=14)
    
    # Add blank lines
    for _ in range(5):
        doc.add_paragraph()
    
    add_centered_paragraph(doc, "Submitted By", bold=True, size=14)
    doc.add_paragraph()
    add_centered_paragraph(doc, "Name: Rojara Samarth Hareshkumar", size=12)
    add_centered_paragraph(doc, "Enrollment Number: D25IT129", size=12)
    
    # Add blank lines
    for _ in range(3):
        doc.add_paragraph()
    
    add_centered_paragraph(doc, "Submitted To", bold=True, size=14)
    doc.add_paragraph()
    add_centered_paragraph(doc, "Project Guide: Assistant Prof. Sagar Patel", size=12)
    
    # Add blank lines
    for _ in range(3):
        doc.add_paragraph()
    
    add_centered_paragraph(doc, "Smt. Kundanben Dinsha Patel Department of Information Technology", size=12)
    add_centered_paragraph(doc, "CSPIT", size=12)
    add_centered_paragraph(doc, datetime.now().strftime("%B %Y"), size=12)
    
    # Page break
    doc.add_page_break()
    
    # ============ ACKNOWLEDGEMENT ============
    add_heading_with_style(doc, "ACKNOWLEDGEMENT", level=1)
    
    doc.add_paragraph()
    
    ack_text = """I would like to express my sincere gratitude to my project guide, Assistant Prof. Sagar Patel, for the constant support, valuable suggestions, and patient guidance provided throughout the course of this internship project. His feedback helped me improve the design at every stage, from the very first wireframe to the final prototype.

I am also thankful to CSPIT and the Smt. Kundanben Dinsha Patel Department of Information Technology for giving me the opportunity to work on this project and for providing the resources needed to complete it.

I would like to thank my friends and family for their constant encouragement and support during this project. Lastly, I am grateful to the Figma community, whose tutorials and documentation were extremely helpful whenever I got stuck while designing a particular screen."""
    
    add_paragraph_with_style(doc, ack_text)
    
    doc.add_paragraph()
    add_paragraph_with_style(doc, "Rojara Samarth Hareshkumar")
    add_paragraph_with_style(doc, "D25IT129")
    
    # Page break
    doc.add_page_break()
    
    # ============ ABSTRACT ============
    add_heading_with_style(doc, "ABSTRACT", level=1)
    
    doc.add_paragraph()
    
    abstract_text = """Most individuals and families in India face significant difficulty in finding reliable, high-quality photographers for their special occasions, such as weddings and events. The current process often relies on scattered social media searches and word-of-mouth, leading to inconsistent quality and complex booking processes. This project, "UI/UX Design of a Photographer Booking Website," was undertaken to solve this problem for a platform concept named "PhotoNest" by designing a complete, modern, and responsive website interface.

The entire design process was carried out using Figma as the primary UI/UX design and prototyping tool. Wireframes were first sketched to plan the layout of each section, after which high-fidelity mockups were built with a consistent color palette, typography, and component system. The final design covers all major sections of a booking platform: a homepage showcasing the service, a curated shop page with various packages, and a contact page for inquiries and support.

The design was tested for usability across desktop, tablet, and mobile screen sizes to ensure the layout stays clean and readable regardless of the device a customer uses. This report documents the definition, description, requirements, functionality, flow, and outcome of the project, along with its limitations and scope for future improvement."""
    
    add_paragraph_with_style(doc, abstract_text)
    
    # Page break
    doc.add_page_break()
    
    # ============ TABLE OF CONTENTS ============
    add_heading_with_style(doc, "INDEX", level=1)
    doc.add_paragraph()
    
    # Create table for TOC
    toc_data = [
        ("ACKNOWLEDGEMENT", "i"),
        ("ABSTRACT", "ii"),
        ("INDEX", "iii"),
        ("LIST OF FIGURES", "iv"),
        ("LIST OF TABLES", "v"),
        ("CHAPTER 1: PROJECT DEFINITION", "1"),
        ("CHAPTER 2: DESCRIPTION", "4"),
        ("CHAPTER 3: SOFTWARE AND HARDWARE REQUIREMENTS", "7"),
        ("CHAPTER 4: MAJOR FUNCTIONALITY", "9"),
        ("CHAPTER 5: FLOW CHART", "11"),
        ("CHAPTER 6: SCREENSHOTS OF PROJECT OUTPUT", "13"),
        ("CHAPTER 7: LIMITATIONS OF PROJECT", "18"),
        ("CHAPTER 8: OUTCOME", "19"),
        ("CHAPTER 9: FUTURE ENHANCEMENT", "21"),
        ("CHAPTER 10: REFERENCES", "22"),
    ]
    
    table = doc.add_table(rows=len(toc_data), cols=2)
    table.style = 'Table Grid'
    
    for i, (title, page) in enumerate(toc_data):
        # Title cell
        cell_title = table.cell(i, 0)
        p = cell_title.paragraphs[0]
        p.text = title
        p.runs[0].font.size = Pt(12)
        p.runs[0].font.name = 'Times New Roman'
        
        # Page number cell
        cell_page = table.cell(i, 1)
        p = cell_page.paragraphs[0]
        p.text = page
        p.runs[0].font.size = Pt(12)
        p.runs[0].font.name = 'Times New Roman'
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    
    # Page break
    doc.add_page_break()
    
    # ============ LIST OF FIGURES ============
    add_heading_with_style(doc, "LIST OF FIGURES", level=1)
    doc.add_paragraph()
    
    figures_data = [
        ("Fig. 1.1 PhotoNest Home Page", "1"),
        ("Fig. 1.2 The PhotoNest Journey Section", "2"),
        ("Fig. 5.1 User Navigation Flow of the Photographer Booking Website", "11"),
        ("Fig. 6.1 PhotoNest Home Page - Hero Section", "13"),
        ("Fig. 6.2 PhotoNest Home Page - Popular Categories Section", "14"),
        ("Fig. 6.3 PhotoNest Shop Page - Featured and All Packages", "15"),
        ("Fig. 6.4 PhotoNest Shop Page - Package Selection", "16"),
        ("Fig. 6.5 PhotoNest Contact Page", "17"),
    ]
    
    table = doc.add_table(rows=len(figures_data), cols=2)
    table.style = 'Table Grid'
    
    for i, (title, page) in enumerate(figures_data):
        cell_title = table.cell(i, 0)
        p = cell_title.paragraphs[0]
        p.text = title
        p.runs[0].font.size = Pt(12)
        p.runs[0].font.name = 'Times New Roman'
        
        cell_page = table.cell(i, 1)
        p = cell_page.paragraphs[0]
        p.text = page
        p.runs[0].font.size = Pt(12)
        p.runs[0].font.name = 'Times New Roman'
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    
    doc.add_page_break()
    
    # ============ LIST OF TABLES ============
    add_heading_with_style(doc, "LIST OF TABLES", level=1)
    doc.add_paragraph()
    
    tables_data = [
        ("Table 3.1 Software Requirements", "7"),
        ("Table 3.2 Hardware Requirements", "8"),
        ("Table 4.1 Feature Prioritisation", "10"),
    ]
    
    table = doc.add_table(rows=len(tables_data), cols=2)
    table.style = 'Table Grid'
    
    for i, (title, page) in enumerate(tables_data):
        cell_title = table.cell(i, 0)
        p = cell_title.paragraphs[0]
        p.text = title
        p.runs[0].font.size = Pt(12)
        p.runs[0].font.name = 'Times New Roman'
        
        cell_page = table.cell(i, 1)
        p = cell_page.paragraphs[0]
        p.text = page
        p.runs[0].font.size = Pt(12)
        p.runs[0].font.name = 'Times New Roman'
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    
    doc.add_page_break()
    
    # ============ CHAPTER 1: PROJECT DEFINITION ============
    add_heading_with_style(doc, "CHAPTER 1: PROJECT DEFINITION", level=1)
    doc.add_paragraph()
    
    # 1.1 INTRODUCTION
    add_heading_with_style(doc, "1.1 INTRODUCTION", level=2)
    
    intro_text = """The project "UI/UX Design of a Photographer Booking Website" aims to design a complete, modern, and user-friendly website interface for a platform named "PhotoNest." PhotoNest is a concept that connects users with India's top photographers for weddings, events, and portraits. The design was created using Figma for wireframing and prototyping. The report documents the entire process, from research and wireframing to the final high-fidelity prototype."""
    
    add_paragraph_with_style(doc, intro_text)
    doc.add_paragraph()
    
    # 1.2 PROBLEM STATEMENT
    add_heading_with_style(doc, "1.2 PROBLEM STATEMENT", level=2)
    
    problem_text = """In India, finding and booking a reliable photographer for a special event is often a difficult and unreliable process. Customers have to search through social media, rely on inconsistent word-of-mouth, and deal with complex, non-transparent booking procedures. This leads to stress, wasted time, and often unsatisfactory results. Most existing solutions lack a centralized, trusted platform that allows users to easily browse portfolios, compare packages, and book services online with confidence. The goal of this project is to design an interface that solves this problem by creating a professional, visually appealing, and functional website design for a photographer booking platform."""
    
    add_paragraph_with_style(doc, problem_text)
    doc.add_paragraph()
    
    # 1.3 OBJECTIVES OF THE PROJECT
    add_heading_with_style(doc, "1.3 OBJECTIVES OF THE PROJECT", level=2)
    
    objectives = [
        "To design a clean, modern, and responsive UI/UX for a photographer booking website using Figma.",
        "To create a consistent visual design system (colours, typography, spacing, and components) that reflects the brand's premium and trustworthy nature.",
        "To design an easy-to-use browsing and booking flow for photography packages.",
        "To ensure the design works well across desktop, tablet, and mobile screen sizes.",
        "To document the entire design and development process in a structured project report.",
    ]
    
    for obj in objectives:
        p = doc.add_paragraph()
        run = p.add_run(f"• {obj}")
        run.font.size = Pt(12)
        run.font.name = 'Times New Roman'
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.left_indent = Inches(0.5)
    
    doc.add_paragraph()
    
    # 1.4 SCOPE OF THE PROJECT
    add_heading_with_style(doc, "1.4 SCOPE OF THE PROJECT", level=2)
    
    scope_text = """The scope of this project is limited to the UI/UX design and interactive prototyping stage of the website — it does not include actual front-end or back-end development. The target users of the design are photographers who wish to showcase their work and customers looking to book photography services. The deliverable of the project is a high-fidelity, click-through Figma prototype accompanied by this documentation. Actual coding, database integration, payment processing, and deployment to a live server fall outside the scope of this internship and are noted as future enhancements in Chapter 9."""
    
    add_paragraph_with_style(doc, scope_text)
    
    doc.add_page_break()
    
    # ============ CHAPTER 2: DESCRIPTION ============
    add_heading_with_style(doc, "CHAPTER 2: DESCRIPTION", level=1)
    doc.add_paragraph()
    
    # 2.1 DESIGN PROCESS
    add_heading_with_style(doc, "2.1 DESIGN PROCESS", level=2)
    
    process_text = """The project began with research on how popular booking and portfolio websites are structured, followed by low-fidelity wireframes sketched directly in Figma to decide the placement of the navigation bar, hero banner, category cards, and package displays. Once the layout felt right, the wireframes were converted into high-fidelity mockups with real colours, fonts, icons, and images. Each screen went through multiple rounds of review and refinement before being finalised as part of the interactive prototype."""
    
    add_paragraph_with_style(doc, process_text)
    doc.add_paragraph()
    
    # 2.2 VISUAL DESIGN SYSTEM
    add_heading_with_style(doc, "2.2 VISUAL DESIGN SYSTEM", level=2)
    
    # 2.2.1 Colour Palette
    add_heading_with_style(doc, "2.2.1 Colour Palette", level=3)
    
    colour_text = """A clean and professional colour palette was chosen for the design. The scheme uses a deep navy or dark background for headers and footers to establish a premium, modern feel. A soft cream or white is used for the main content areas to ensure readability. Warm gold or amber accents are used for key call-to-action buttons and highlights, giving the brand a sense of value and celebration."""
    
    add_paragraph_with_style(doc, colour_text)
    doc.add_paragraph()
    
    # 2.2.2 Typography
    add_heading_with_style(doc, "2.2.2 Typography", level=3)
    
    typography_text = """A clean and modern sans-serif typeface was used for the entire design to ensure maximum legibility across all devices. Bold, large font sizes are used for headings to create a strong visual hierarchy, while smaller, lighter weights are used for descriptive text to make the information easy to digest."""
    
    add_paragraph_with_style(doc, typography_text)
    doc.add_paragraph()
    
    # 2.3 WEBSITE SECTIONS OVERVIEW
    add_heading_with_style(doc, "2.3 WEBSITE SECTIONS OVERVIEW", level=2)
    
    sections_text = """The final design is organised into the following major sections across three main pages:

Home Page:
1. Hero / Landing Section: Full-width banner with the tagline "Capture Your Moments with India's Best Photographers" and a prominent search bar with "Category" and "Dates" filters.
2. Popular Categories: Cards displaying different photography categories (Wedding, Portraits, Events, Fashion) with a "View all →" link.
3. PhotoNest Journey: A section highlighting the company's story, mission, and key statistics (10k+ Photographers, 50k+ Moments Captured, 200+ Cities Covered).

Shop Page:
4. Package Filters: A header with "Choose Your Perfect Package" and a filter bar allowing users to filter by Category, Price Range, City, and a search box.
5. Featured Packages: A premium package displayed with a "Featured" badge and detailed inclusions.
6. All Available Packages: A grid displaying all available packages with their name, price, a short description, and a "Book Now" button.

Contact Page:
7. Contact Form: A simple form with fields for "Full Name," "Subject," and "Message" for users to send inquiries.
8. Contact Information: A section displaying the office address, phone number, email, and social media links.
9. Footer: Replicated across all pages, this section contains the company description, links to "Explore," "Company," legal pages, and social media icons."""
    
    add_paragraph_with_style(doc, sections_text)
    doc.add_paragraph()
    
    # 2.4 USABILITY AND ACCESSIBILITY CONSIDERATIONS
    add_heading_with_style(doc, "2.4 USABILITY AND ACCESSIBILITY CONSIDERATIONS", level=2)
    
    usability_text = """Alongside the visual design, a few usability principles were kept in mind throughout the project. Buttons and form fields were sized generously so that they remain easy to tap on a touchscreen. The colour palette was checked to ensure sufficient contrast between text and background for readability. Navigation was kept simple, with all major sections accessible from the main navigation bar. These considerations are treated as a starting point rather than a full accessibility audit, which is noted as a limitation in Chapter 7 and as a future enhancement in Chapter 9."""
    
    add_paragraph_with_style(doc, usability_text)
    
    doc.add_page_break()
    
    # ============ CHAPTER 3: SOFTWARE AND HARDWARE REQUIREMENTS ============
    add_heading_with_style(doc, "CHAPTER 3: SOFTWARE AND HARDWARE REQUIREMENTS", level=1)
    doc.add_paragraph()
    
    # 3.1 SOFTWARE REQUIREMENTS
    add_heading_with_style(doc, "3.1 SOFTWARE REQUIREMENTS", level=2)
    
    sw_text = """The table below lists the software tools used to design and document this project."""
    add_paragraph_with_style(doc, sw_text)
    doc.add_paragraph()
    
    # Software Requirements Table
    sw_data = [
        ("Software", "Purpose"),
        ("Figma (Web / Desktop App)", "Primary tool used for wireframing, UI design, and interactive prototyping."),
        ("Web Browser (Chrome / Edge)", "Used to preview the Figma prototype and export assets."),
        ("Operating System", "Windows 10 / 11 or macOS (any OS that supports a modern browser)."),
    ]
    
    table = doc.add_table(rows=len(sw_data), cols=2)
    table.style = 'Table Grid'
    
    for i, (sw, purpose) in enumerate(sw_data):
        cell_sw = table.cell(i, 0)
        p = cell_sw.paragraphs[0]
        run = p.add_run(sw)
        run.font.size = Pt(12)
        run.font.name = 'Times New Roman'
        if i == 0:
            run.bold = True
        
        cell_purpose = table.cell(i, 1)
        p = cell_purpose.paragraphs[0]
        run = p.add_run(purpose)
        run.font.size = Pt(12)
        run.font.name = 'Times New Roman'
        if i == 0:
            run.bold = True
    
    doc.add_paragraph()
    add_paragraph_with_style(doc, "Table 3.1 Software Requirements", bold=True, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    doc.add_paragraph()
    
    # 3.2 HARDWARE REQUIREMENTS
    add_heading_with_style(doc, "3.2 HARDWARE REQUIREMENTS", level=2)
    
    hw_text = """The table below lists the minimum recommended hardware to run the software above comfortably."""
    add_paragraph_with_style(doc, hw_text)
    doc.add_paragraph()
    
    # Hardware Requirements Table
    hw_data = [
        ("Hardware", "Specification"),
        ("Processor", "Intel Core i3 (or equivalent) and above."),
        ("RAM", "Minimum 4 GB (8 GB recommended for smooth Figma performance)."),
        ("Storage", "At least 2 GB of free disk space."),
        ("Display", "1366 × 768 resolution or higher, for comfortable design work."),
        ("Internet Connection", "Stable connection, since Figma is a cloud-based tool."),
        ("Input Devices", "Keyboard and mouse / trackpad."),
    ]
    
    table = doc.add_table(rows=len(hw_data), cols=2)
    table.style = 'Table Grid'
    
    for i, (hw, spec) in enumerate(hw_data):
        cell_hw = table.cell(i, 0)
        p = cell_hw.paragraphs[0]
        run = p.add_run(hw)
        run.font.size = Pt(12)
        run.font.name = 'Times New Roman'
        if i == 0:
            run.bold = True
        
        cell_spec = table.cell(i, 1)
        p = cell_spec.paragraphs[0]
        run = p.add_run(spec)
        run.font.size = Pt(12)
        run.font.name = 'Times New Roman'
        if i == 0:
            run.bold = True
    
    doc.add_paragraph()
    add_paragraph_with_style(doc, "Table 3.2 Hardware Requirements", bold=True, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    
    doc.add_page_break()
    
    # ============ CHAPTER 4: MAJOR FUNCTIONALITY ============
    add_heading_with_style(doc, "CHAPTER 4: MAJOR FUNCTIONALITY", level=1)
    doc.add_paragraph()
    
    # 4.1 KEY FUNCTIONAL FEATURES
    add_heading_with_style(doc, "4.1 KEY FUNCTIONAL FEATURES", level=2)
    
    features_text = """The following key functionalities were planned and designed as part of the PhotoNest website UI/UX:"""
    add_paragraph_with_style(doc, features_text)
    doc.add_paragraph()
    
    features = [
        "Responsive Navigation Bar: Logo, menu links (Photographers, Categories, How it Works), Login, and SignUp buttons.",
        "Hero Banner with Advanced Search: Prominent search bar with filters for \"Category\" and \"Dates\" to quickly find photographers.",
        "Popular Categories: Visually appealing cards for \"Wedding,\" \"Portraits,\" \"Events,\" and \"Fashion\" to help users browse by niche.",
        "Package Browsing with Filters: A shop page where users can filter packages by category, price, and city.",
        "Detailed Package Display: Each package card clearly shows its name, price, and key inclusions like coverage hours, number of photos, and deliverables.",
        "Contact Form: A simple, functional form for users to send messages to the platform.",
        "Company Information: A clear presentation of the company's story, mission, and important statistics to build trust.",
        "Comprehensive Footer: Contains all essential legal and navigational links, along with social media icons.",
    ]
    
    for feature in features:
        p = doc.add_paragraph()
        run = p.add_run(f"• {feature}")
        run.font.size = Pt(12)
        run.font.name = 'Times New Roman'
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.left_indent = Inches(0.5)
    
    doc.add_paragraph()
    
    # 4.2 USER INTERACTION FLOW
    add_heading_with_style(doc, "4.2 USER INTERACTION FLOW", level=2)
    
    flow_text = """These features were designed to work together as a single, coherent journey. A visitor typically lands on the home page, uses the search bar to find photographers or browses the popular categories. From there, they can navigate to the \"Shop Page\" to view all available packages. On the shop page, they can use filters to narrow down their options. Once they find a suitable package, they can click \"Book Now.\" Supporting sections such as \"How it Works,\" the company's journey, and the contact page are reachable at any point through the main navigation bar. This interaction flow is illustrated as a flow chart in Chapter 5."""
    
    add_paragraph_with_style(doc, flow_text)
    doc.add_paragraph()
    
    # 4.3 FEATURE PRIORITISATION
    add_heading_with_style(doc, "4.3 FEATURE PRIORITISATION", level=2)
    
    prior_text = """Since the internship duration did not allow every possible feature to be designed to the same depth, the functionalities were prioritised using a simple high/medium/low scheme before design work began, so that the core browsing and booking journeys received the most attention."""
    add_paragraph_with_style(doc, prior_text)
    doc.add_paragraph()
    
    # Feature Prioritisation Table
    prior_data = [
        ("Feature", "Priority"),
        ("Package browsing with filters", "High"),
        ("Package booking call-to-action", "High"),
        ("Hero banner with search", "High"),
        ("Popular categories display", "High"),
        ("Company story and stats", "Medium"),
        ("Contact form", "Medium"),
        ("Social media and legal links", "Low"),
    ]
    
    table = doc.add_table(rows=len(prior_data), cols=2)
    table.style = 'Table Grid'
    
    for i, (feature, priority) in enumerate(prior_data):
        cell_feature = table.cell(i, 0)
        p = cell_feature.paragraphs[0]
        run = p.add_run(feature)
        run.font.size = Pt(12)
        run.font.name = 'Times New Roman'
        if i == 0:
            run.bold = True
        
        cell_priority = table.cell(i, 1)
        p = cell_priority.paragraphs[0]
        run = p.add_run(priority)
        run.font.size = Pt(12)
        run.font.name = 'Times New Roman'
        if i == 0:
            run.bold = True
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    doc.add_paragraph()
    add_paragraph_with_style(doc, "Table 4.1 Feature Prioritisation", bold=True, alignment=WD_ALIGN_PARAGRAPH.CENTER)
    
    doc.add_page_break()
    
    # ============ CHAPTER 5: FLOW CHART ============
    add_heading_with_style(doc, "CHAPTER 5: FLOW CHART", level=1)
    doc.add_paragraph()
    
    # 5.1 NAVIGATION FLOW OF THE WEBSITE
    add_heading_with_style(doc, "5.1 NAVIGATION FLOW OF THE WEBSITE", level=2)
    
    flow_desc_text = """The flow chart below shows how a customer typically navigates through the PhotoNest website, from landing on the home page to booking a photography package."""
    add_paragraph_with_style(doc, flow_desc_text)
    doc.add_paragraph()
    
    # Add placeholder for flow chart
    p = doc.add_paragraph()
    run = p.add_run("Fig. 5.1 User Navigation Flow of the Photographer Booking Website")
    run.font.size = Pt(12)
    run.font.name = 'Times New Roman'
    run.bold = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    doc.add_paragraph()
    
    flow_detail_text = """As shown in the flow chart, the customer first lands on the Homepage. From there, two primary paths are available. The \"Search/Browse\" path allows the user to search for photographers using the hero banner filters or by clicking on a \"Popular Category.\" This leads to the \"Shop Page,\" where all packages are displayed. The user can then apply \"Filters\" to refine their search. Once they find a suitable package, they can click \"Book Now,\" which initiates the booking process and leads to a confirmation state. Alternatively, the user can navigate directly from the Homepage to the \"Shop Page\" via the main navigation. Secondary actions include viewing the \"Contact Page\" to ask questions or reading the \"How it Works\" section. This branching-but-converging structure keeps the interface simple while still supporting the most important customer action: booking a photographer."""
    
    add_paragraph_with_style(doc, flow_detail_text)
    doc.add_paragraph()
    
    # 5.2 TESTING ACROSS BREAKPOINTS
    add_heading_with_style(doc, "5.2 TESTING ACROSS BREAKPOINTS", level=2)
    
    testing_text = """The flow above was verified by clicking through the Figma prototype at a standard breakpoint to confirm that every step remained reachable. The design was created with a mobile-first mindset, ensuring that on smaller screens, the navigation bar collapses into a hamburger menu, and the layout stacks vertically. However, the underlying sequence of steps stays identical to the desktop flow shown above. Keeping the flow itself unchanged across devices, and only adapting the layout, was a deliberate decision to make the design easier for a developer to implement consistently later on."""
    
    add_paragraph_with_style(doc, testing_text)
    
    doc.add_page_break()
    
    # ============ CHAPTER 6: SCREENSHOTS OF PROJECT OUTPUT ============
    add_heading_with_style(doc, "CHAPTER 6: SCREENSHOTS OF PROJECT OUTPUT", level=1)
    
    intro_screenshots = """This chapter presents screenshots of the final designed interface, rendered from the high-fidelity prototype."""
    add_paragraph_with_style(doc, intro_screenshots)
    doc.add_paragraph()
    
    # 6.1 HOMEPAGE - HERO SECTION
    add_heading_with_style(doc, "6.1 HOMEPAGE - HERO SECTION", level=2)
    
    p = doc.add_paragraph()
    run = p.add_run("Fig. 6.1 PhotoNest Home Page - Hero Section")
    run.font.size = Pt(12)
    run.font.name = 'Times New Roman'
    run.bold = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    hero_text = """The hero section introduces PhotoNest with a full-width banner, a compelling tagline, and a user-friendly search bar. The search bar is designed to be the primary call-to-action, allowing a visitor to immediately start looking for photographers by category and date, making the website's purpose clear from the first glance."""
    add_paragraph_with_style(doc, hero_text)
    doc.add_paragraph()
    
    # 6.2 HOMEPAGE - POPULAR CATEGORIES
    add_heading_with_style(doc, "6.2 HOMEPAGE - POPULAR CATEGORIES", level=2)
    
    p = doc.add_paragraph()
    run = p.add_run("Fig. 6.2 PhotoNest Home Page - Popular Categories Section")
    run.font.size = Pt(12)
    run.font.name = 'Times New Roman'
    run.bold = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    categories_text = """This section displays the main photography categories as visual cards. This allows users to quickly navigate to their specific area of interest. The \"View all →\" link offers a direct path to a more comprehensive list, indicating that the website serves a wide range of photography needs."""
    add_paragraph_with_style(doc, categories_text)
    doc.add_paragraph()
    
    # 6.3 SHOP PAGE - PACKAGES
    add_heading_with_style(doc, "6.3 SHOP PAGE - PACKAGES", level=2)
    
    p = doc.add_paragraph()
    run = p.add_run("Fig. 6.3 PhotoNest Shop Page - Featured and All Packages")
    run.font.size = Pt(12)
    run.font.name = 'Times New Roman'
    run.bold = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    packages_text = """The shop page is designed as a marketplace for photography packages. It features a \"Featured Packages\" section to highlight premium or popular options, followed by a grid of \"All Available Packages.\" Each package card is designed to be clear and scannable, providing essential information at a glance."""
    add_paragraph_with_style(doc, packages_text)
    doc.add_paragraph()
    
    # 6.4 SHOP PAGE - PACKAGE SELECTION
    add_heading_with_style(doc, "6.4 SHOP PAGE - PACKAGE SELECTION", level=2)
    
    p = doc.add_paragraph()
    run = p.add_run("Fig. 6.4 PhotoNest Shop Page - Package Selection")
    run.font.size = Pt(12)
    run.font.name = 'Times New Roman'
    run.bold = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    selection_text = """This screenshot shows a closer look at an individual package card. It provides a clear breakdown of the service details, including coverage duration, number of photos, and specific deliverables. The prominent \"Book Now\" button makes the next step easy and unambiguous for the user."""
    add_paragraph_with_style(doc, selection_text)
    doc.add_paragraph()
    
    # 6.5 CONTACT PAGE
    add_heading_with_style(doc, "6.5 CONTACT PAGE", level=2)
    
    p = doc.add_paragraph()
    run = p.add_run("Fig. 6.5 PhotoNest Contact Page")
    run.font.size = Pt(12)
    run.font.name = 'Times New Roman'
    run.bold = True
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    contact_text = """The contact page is clean and functional, featuring a simple form for user inquiries alongside essential company contact information and social media links. This makes it easy for users to reach out for support or questions, enhancing the platform's trustworthiness."""
    add_paragraph_with_style(doc, contact_text)
    
    doc.add_page_break()
    
    # ============ CHAPTER 7: LIMITATIONS OF PROJECT ============
    add_heading_with_style(doc, "CHAPTER 7: LIMITATIONS OF PROJECT", level=1)
    doc.add_paragraph()
    
    # 7.1 DESIGN AND PROTOTYPE LIMITATIONS
    add_heading_with_style(doc, "7.1 DESIGN AND PROTOTYPE LIMITATIONS", level=2)
    
    limitations_text = """The project is a UI/UX design and prototype only; it is not connected to a live backend or database, so actions like booking a package do not actually store data or process transactions. Payment gateway integration has not been designed, as this was outside the scope of the UI/UX task. The images used are illustrative and were sourced/created for demonstration; a real platform would need original photography and licensing. Usability testing was limited to the designer's own review and a few peers; a larger sample of real users would give more reliable feedback. Accessibility aspects such as screen-reader support were considered but not fully audited. The prototype was tested mainly on the Figma platform; behaviour on some older or less common browsers has not been verified."""
    
    add_paragraph_with_style(doc, limitations_text)
    
    doc.add_page_break()
    
    # ============ CHAPTER 8: OUTCOME ============
    add_heading_with_style(doc, "CHAPTER 8: OUTCOME", level=1)
    doc.add_paragraph()
    
    # 8.1 PROJECT DELIVERABLES
    add_heading_with_style(doc, "8.1 PROJECT DELIVERABLES", level=2)
    
    deliverables_text = """By the end of this internship project, a complete and polished UI/UX design for a photographer booking website was successfully created in Figma. The final output includes a consistent design system (colours, typography, and reusable components), a clear user flow from browsing categories to booking a package, and a responsive layout that adapts across desktop, tablet, and mobile screens."""
    
    add_paragraph_with_style(doc, deliverables_text)
    doc.add_paragraph()
    
    # 8.2 PERSONAL LEARNING OUTCOMES
    add_heading_with_style(doc, "8.2 PERSONAL LEARNING OUTCOMES", level=2)
    
    learning_text = """On a personal level, this project helped me learn how to plan a website from scratch - starting with wireframes, moving to high-fidelity screens, and finally preparing a presentable prototype. I also became much more comfortable using Figma's components, auto-layout, and prototyping features. Overall, the project gave me practical, hands-on experience of the real UI/UX design process used in the industry, including how design decisions around colour, typography, and layout directly affect how a professional and trustworthy an interface feels to a customer."""
    
    add_paragraph_with_style(doc, learning_text)
    doc.add_paragraph()
    
    # 8.3 SKILLS GAINED
    add_heading_with_style(doc, "8.3 SKILLS GAINED", level=2)
    
    skills = [
        "Structuring a design project through discovery, wireframing, high-fidelity design, and prototyping stages.",
        "Building and reusing Figma components, auto-layout frames, and shared design tokens.",
        "Creating a coherent colour palette and typographic system for a brand.",
        "Designing an intuitive browsing and booking flow for a service-based platform.",
        "Adapting a single design to desktop, tablet, and mobile breakpoints.",
        "Organising and documenting a design project as a formal written report.",
    ]
    
    for skill in skills:
        p = doc.add_paragraph()
        run = p.add_run(f"• {skill}")
        run.font.size = Pt(12)
        run.font.name = 'Times New Roman'
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.left_indent = Inches(0.5)
    
    doc.add_page_break()
    
    # ============ CHAPTER 9: FUTURE ENHANCEMENT ============
    add_heading_with_style(doc, "CHAPTER 9: FUTURE ENHANCEMENT", level=1)
    doc.add_paragraph()
    
    # 9.1 PLANNED ENHANCEMENTS
    add_heading_with_style(doc, "9.1 PLANNED ENHANCEMENTS", level=2)
    
    enhancements = [
        "Convert the Figma design into a fully functional website using HTML, CSS, JavaScript, and a backend framework.",
        "Connect the booking system to a real database so that bookings are actually stored and managed.",
        "Integrate a secure online payment gateway for processing bookings.",
        "Add a dedicated Photographer Dashboard where photographers can manage their portfolios, availability, and bookings.",
        "Add a customer profile system to track booking history, saved photographers, and favourites.",
        "Conduct a full usability testing round with real users and refine the design based on their feedback.",
        "Improve accessibility by auditing colour contrast and adding proper screen-reader support.",
        "Add multilingual support so the website can reach a wider range of customers across India.",
    ]
    
    for enhancement in enhancements:
        p = doc.add_paragraph()
        run = p.add_run(f"• {enhancement}")
        run.font.size = Pt(12)
        run.font.name = 'Times New Roman'
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.left_indent = Inches(0.5)
    
    doc.add_page_break()
    
    # ============ CHAPTER 10: REFERENCES ============
    add_heading_with_style(doc, "CHAPTER 10: REFERENCES", level=1)
    doc.add_paragraph()
    
    references = [
        "[1] Figma — official website and design tool used for UI/UX design and prototyping: https://www.figma.com",
        "[2] Figma Help Center — documentation on components, auto-layout, and prototyping: https://help.figma.com",
        "[3] Google Fonts — source of the typefaces used in the design: https://fonts.google.com",
        "[4] Nielsen Norman Group — UX research articles referred to for usability best practices: https://www.nngroup.com/articles/",
        "[5] Font Awesome — icon library referenced for navigation and section icons: https://fontawesome.com",
    ]
    
    for ref in references:
        p = doc.add_paragraph()
        run = p.add_run(ref)
        run.font.size = Pt(12)
        run.font.name = 'Times New Roman'
        p.paragraph_format.line_spacing = 1.5
        p.paragraph_format.space_after = Pt(6)
    
    # Save document
    doc.save('PhotoNest_Internship_Report.docx')
    print("Report created successfully: PhotoNest_Internship_Report.docx")

if __name__ == "__main__":
    create_report()