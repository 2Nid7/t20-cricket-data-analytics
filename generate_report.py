import docx
from docx.shared import Inches, Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement, ns

doc = docx.Document()

# 1. Setup A4 Size and Margins
section = doc.sections[0]
section.page_height = Cm(29.7)
section.page_width = Cm(21.0)
section.top_margin = Inches(1.0)
section.bottom_margin = Inches(1.0)
section.right_margin = Inches(1.0)
section.left_margin = Inches(1.25)

# 2. Setup Page Numbers in bottom middle
def add_page_number(run):
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(ns.qn('w:fldCharType'), 'begin')
    instrText = OxmlElement('w:instrText')
    instrText.set(ns.qn('xml:space'), 'preserve')
    instrText.text = "PAGE"
    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(ns.qn('w:fldCharType'), 'end')
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)

footer = section.footer
footer_para = footer.paragraphs[0]
footer_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_page_number(footer_para.add_run())

# 3. Setup General Font styles
style = doc.styles['Normal']
font = style.font
font.name = 'Times New Roman'
font.size = Pt(12)

# Heading 1
heading_style = doc.styles['Heading 1']
heading_font = heading_style.font
heading_font.name = 'Times New Roman'
heading_font.size = Pt(14)
heading_font.bold = True
heading_font.color.rgb = docx.shared.RGBColor(0, 0, 0)

# Heading 2
subheading_style = doc.styles['Heading 2']
subheading_font = subheading_style.font
subheading_font.name = 'Times New Roman'
subheading_font.size = Pt(14)
subheading_font.bold = True
subheading_font.color.rgb = docx.shared.RGBColor(0, 0, 0)

def add_heading(text, level=1):
    p = doc.add_heading(text, level)
    # Ensure it's not justified, just left aligned
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    return p

def add_paragraph(text, is_bold_prefix=False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    p.paragraph_format.space_after = Pt(12)
    
    run = p.add_run(text)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(12)
    if is_bold_prefix:
        run.bold = True
    return p

def add_paragraph_with_prefix(prefix, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    p.paragraph_format.space_after = Pt(12)
    
    run_prefix = p.add_run(prefix)
    run_prefix.font.name = 'Times New Roman'
    run_prefix.font.size = Pt(12)
    run_prefix.bold = True
    
    run_text = p.add_run(text)
    run_text.font.name = 'Times New Roman'
    run_text.font.size = Pt(12)
    return p

def add_bullet(text):
    p = doc.add_paragraph(style='List Bullet')
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    run = p.add_run(text)
    run.font.name = 'Times New Roman'
    run.font.size = Pt(12)

def add_custom_table(doc, headers, data):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = 'Table Grid'
    hdr_cells = table.rows[0].cells
    for i, header in enumerate(headers):
        hdr_cells[i].text = header
        for paragraph in hdr_cells[i].paragraphs:
            for run in paragraph.runs:
                run.font.bold = True
                run.font.name = 'Times New Roman'
                run.font.size = Pt(11)
                
    for row_data in data:
        row_cells = table.add_row().cells
        for i, cell_val in enumerate(row_data):
            row_cells[i].text = str(cell_val)
            for paragraph in row_cells[i].paragraphs:
                for run in paragraph.runs:
                    run.font.name = 'Times New Roman'
                    run.font.size = Pt(11)
                    
    doc.add_paragraph() # Add a small spacing paragraph


# Add Title (Centered, bold)
title_para = doc.add_paragraph()
title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
title_run = title_para.add_run('Seminar Report:\nData Analytics on T20 Cricket Players')
title_run.font.name = 'Times New Roman'
title_run.font.size = Pt(18)
title_run.bold = True
title_para.paragraph_format.space_after = Pt(24)

# CHAPTER 1
add_heading('Chapter-1: Introduction', level=1)
add_paragraph("Title of the seminar topic: ", is_bold_prefix=True)
add_paragraph("Data Analytics on T20 Cricket Players: Unlocking Insights and Evaluating the \"Best 11\" Team using Power BI.")

add_paragraph("Background and importance of the topic: ", is_bold_prefix=True)
add_paragraph("""In recent years, the intersection of sports and data analytics has profoundly changed how teams, franchises, and coaches evaluate sports performance. Cricket, specifically the T20 format, is a fast-paced game heavily dependent on situational awareness and rapid decision-making. Minor fluctuations in standard metrics such as strike rates or economy rates often decide the outcome of the match. For tournament scouts assembling the optimal playing XI, intuition and experience alone are no longer sufficient. Comprehensive data mining and advanced statistical metrics represent the foundation of modern sports management. Thus, performing deep analytics on historical player data, such as the 2022 World Cup dataset, highlights the crucial importance of replacing traditional qualitative assessments with empirical, data-driven methodologies. Such approaches maximize team efficiency, balance player roles, and reveal previously unseen tactical advantages. This topic is of paramount educational importance for learning an end-to-end data pipeline: spanning data collection from live web environments to ultimate business intelligence delivery.""")
add_paragraph("""Furthermore, the proliferation of available granular data sets, such as ball-by-ball commentary tables, encourages a shift away from rudimentary accumulative markers (runs, average) towards profound contextual indices. This background fundamentally stresses the shift occurring inside professional talent acquisition models where specialized tools dictate investments rather than conventional scouting metrics.""")

add_paragraph("Objectives of the seminar: ", is_bold_prefix=True)
add_paragraph("""The primary objective of this seminar work is to demonstrate a comprehensive, end-to-end data analytics pipeline applied to T20 cricket player performance. Specifically, the goals encompass the extraction of vital match and player statistics direct from popular online sources like ESPNCricinfo, systematic data cleansing and transformation using Python, and subsequent modeling to discover impactful metrics. A major secondary objective is utilizing Data Analysis Expressions (DAX) to generate tailored performance markers—including boundary percentages, dot ball percentages, and relative strike velocities. Ultimately, the focus lies on aggregating these insights into interactive, user-friendly Power BI dashboards that empower stakeholders to strategically construct a formidable playing 11 squad under various customized constraints.""")

add_paragraph("Brief overview of the approach or methodology used to study the topic: ", is_bold_prefix=True)
add_paragraph("""The methodology adopted for this project was systematically divided into four critical phases. Phase one concentrated on data acquisition, leveraging custom JavaScript snippets to scrape real-time website code strings, packaging the derived structural elements into raw JSON representations. Phase two involved an intricate ETL (Extract, Transform, Load) procedure designed in a Jupyter environment using the Pandas library. Here, hierarchical JSON parameters were completely flattened, and relational links, predominantly through unique match identifiers, were established. Phase three centered around conceptual data modeling, importing tabular CSVs inside Power BI, mapping multidimensional relationships, and executing DAX equations to unearth nuanced player statistics. Finally, phase four utilized visual mock-ups to construct final scalable dashboard views, filtering players dynamically via multifaceted parameters encompassing strike capabilities, wicket densities, fielding prowess, and more.""")
doc.add_page_break()

# CHAPTER 2
add_heading('Chapter-2: Literature Review', level=1)
add_paragraph("""The rapid evolution of sports analytics has been the subject of extensive academic and industry review. Historically, cricket analytics largely relied strictly on rudimentary metrics: total runs, batting averages, total wickets, and basic economy rates. Early frameworks frequently failed to encapsulate match contexts or dynamic game phases, significantly limiting their tactical value. Recent literature has consistently highlighted the urgent transition towards "context-aware" analytics. Advanced machine learning models and refined statistical measurements have come into focus in the last decade, fundamentally altering player auctions in franchise cricket structures like the IPL (Indian Premier League) or Big Bash League.""")

add_paragraph("""A multitude of studies indicate that the standard deterministic calculations of batting averages yield minimal predictive advantage regarding future match success in T20 tournaments scenarios. Instead, complex metrics derived from high-frequency ball-by-ball datasets prove significantly more valuable. For example, boundary density metrics alongside non-boundary strike rotation measurements actively showcase a player's ability to maintain offensive momentum during the crucial middle overs—typically between overs 7 and 15. Furthermore, analyzing bowling effectiveness during specific match segments such as the 'powerplay' or 'death overs' enables managers to recognize compartmentalized utility rather than broadly assuming all-round efficacy. Prominent sports analysts frequently advocate that isolated phase analysis generates exponentially better team chemistry, an observation validated extensively in international tournament simulations.""")

add_paragraph("""Web scraping methodologies present an ever-present theme in modern data gathering literature, where automated harvesting models using object-oriented scripting (such as JavaScript DOM parsing or Python BeautifulSoup libraries) offer vast, democratized access to public historical datasets. Specifically, ESPNCricinfo has remained an industry gold standard due to its comprehensive and robust statistical archives. Many collegiate investigations center entirely around parsing hierarchical tree structures generated by ESPNCricinfo tables to reconstruct match simulations. Moreover, overcoming nested JSON architecture is famously discussed in database optimization studies handling non-relational database outputs.""")

add_paragraph("""The ongoing discourse regarding data visualization architectures additionally places heavy emphasis on intuitive dashboards. Tools like Microsoft Power BI or Tableau are extensively praised in recent informatics journals for their robust calculation engines coupled directly with high-usability graphical interfaces, allowing cross-sectional dimensional slicing of large data pools. Building upon this literature, this seminar project fuses automated retrieval scripting, Pandas-based manipulation, and advanced DAX visualization strategies to create a highly modernized sports analytics application. Implementing the structural insights parsed directly from contemporary sports literature elevates this undertaking from a generic software exercise into a deeply tactical validation test.""")
doc.add_page_break()

# CHAPTER 3
add_heading('Chapter-3: Conceptual Study / Seminar Work', level=1)

add_paragraph("Explanation of core concepts related to the topic: ", is_bold_prefix=True)
add_paragraph("""At the core of this project are multiple foundational paradigms: web data extraction, multi-dimensional relational modeling, and business intelligence reporting. Web data extraction is the automated operation of retrieving unstructured or semi-structured information directly from web sources and structuring it contextually. Multi-dimensional relational modeling refers to connecting disparate datasets through primary and foreign keys. In this project, a Star Schema topology was formulated involving a central 'Fact' table housing quantitative metrics (like runs scored or balls faced) surrounded by respective 'Dimension' tables detailing context (such as player attributes or specific match conditions). Business intelligence reporting serves as the culmination, applying graphical heuristics and calculated indicators to raw facts to promote actionable human interpretations. Applying these frameworks synchronously guarantees rigorous data sanitation alongside fluid graphical interpretation.""")

add_paragraph("Table: Data Dictionary (Star Schema)", is_bold_prefix=True)
headers_2 = ['Table Name', 'Schema Type', 'Description', 'Key Attributes / Columns']
data_2 = [
    ['dim_match_summary', 'Dimension', 'Contextual details of individual matches', 'match_id, team1, team2, match_date, winner, margin'],
    ['dim_players', 'Dimension', 'Player biographical and functional role information', 'player_name, team, playing_role, batting_style, bowling_style'],
    ['fact_batting_summary', 'Fact', 'Quantitative batting performances per match', 'match_id, player_name, runs, balls, 4s, 6s, strike_rate, out/not_out'],
    ['fact_bowling_summary', 'Fact', 'Quantitative bowling performances per match', 'match_id, player_name, overs, maidens, runs_conceded, wickets, economy']
]
add_custom_table(doc, headers_2, data_2)

add_paragraph("Description of models, algorithms, or system architecture: ", is_bold_prefix=True)
add_paragraph("""The architectural flow operates iteratively across distinct technological layers. The architecture is broadly tiered into the Data Collection Layer, the Transformation Layer, and the Presentation Layer. 
In the Data Collection Layer, specialized scripts execute document object model (DOM) navigation to extract node elements corresponding to match results, compiling them into a lightweight localized JSON framework. 
The Transformation Layer, facilitated via Python's Pandas algorithms, performs systematic flattening routines. A distinct mapping algorithm is utilized here: a loop iterates through match summary strings, composing a unified 'match_id' dictionary bridging team combination keys, thus creating relational integrity across the distinct table domains.
Finally, the Presentation layer, implemented in Power BI Desktop, integrates DAX algorithms. Examples include sophisticated logical iterators creating contextualized calculations like: Strike_Rate = DIVIDE(SUM(Fact_Batting[Runs]), SUM(Fact_Batting[Balls])) * 100.""")

add_paragraph("Table: Architectural Workflow Matrix", is_bold_prefix=True)
headers_1 = ['Project Phase', 'Primary Tools/Technologies', 'Input Data Format', 'Output Data Format', 'Key Objectives']
data_1 = [
    ['1. Data Extraction', 'JavaScript (DOM Parsing)', 'HTML (ESPNCricinfo)', 'JSON', 'Automated harvesting of match results, batting/bowling summaries, and player profiles.'],
    ['2. Data Transformation', 'Python, Pandas, Jupyter', 'JSON', 'CSV (dim & fact tables)', 'Flattening nested arrays, handling missing values, and generating a unique match_id linking key.'],
    ['3. Data Modeling', 'Power Query, Power Pivot', 'CSV', 'Relational Data Model', 'Mapping multidimensional Star Schema relationships between Fact and Dimension tables.'],
    ['4. Visualization', 'Power BI Desktop, DAX', 'Relational Data Model', 'Interactive Dashboards', 'Developing contextual metrics (boundary %, dot ball %) and applying dynamic user filters for team selection.']
]
add_custom_table(doc, headers_1, data_1)

add_paragraph("Workflow diagrams or conceptual frameworks: ", is_bold_prefix=True)
add_paragraph("""The conceptual workflow of this robust data tracking pipeline mimics industry-standard data operations:""")

# DFD Placeholder and text generator
add_paragraph("[ IMAGE PLACEHOLDER FOR DFD: Insert the Mermaid generated image below this line ]", is_bold_prefix=True)

dfd_code = """graph TD
    A[ESPNCricinfo Web Pages] -->|Web Scraping JavaScript| B[(Raw Data JSON Files)]
    B -->|ETL & Data Cleaning Python & Pandas| C[(Structured Data CSV Files)]
    subgraph Power BI Environment
        C -->|Data Modeling Power Query| D[Star Schema Data Model]
        D -->|Advanced Calculations DAX Measures| E[Calculated Metrics Strike Rate, etc.]
        E -->|UI Design| F[Interactive Dashboard]
    end
    F -->|Dynamic Filtering| G((Optimal 'Best 11' Team Selection))"""
p_dfd = doc.add_paragraph()
run_dfd = p_dfd.add_run("Mermaid Code (for external DFD compilation):\n" + dfd_code)
run_dfd.font.name = 'Courier New'
run_dfd.font.size = Pt(9)
p_dfd.alignment = WD_ALIGN_PARAGRAPH.LEFT
add_bullet("Extraction Phase: DOM Manipulation scripts continually scrape espncricinfo.com ensuring comprehensive data capture covering Matches, Batting instances, Bowling iterations, and individual Players details.")
add_bullet("JSON Dump Storage: Extracted variables push their specific dictionary elements to static JSON containers, maintaining hierarchy and key-value mapping.")
add_bullet("Python Wrangling Operations: A designated Jupyter environment script iteratively cleans null variables, resolves duplicate array entries, and joins unique associative keys, eventually manufacturing standardized CSV file endpoints.")
add_bullet("Data Mashing via Power Query: Connecting CSV datasets seamlessly, verifying explicit data types upon importation, and strictly shaping the dimensional analysis framework.")
add_bullet("DAX Measure Configurations: Crafting highly advanced aggregate functions incorporating iterators and time-intelligence principles to permit nuanced contextual evaluations.")
add_bullet("Interactive Dashboard Construction: Explicit UI framing directly aligned with visual guidelines proposed by Mock-Up.pptx, enabling fully dynamic, multi-slicer user-driven filtering parameters.")

add_paragraph("Tools, platforms, or technologies studied: ", is_bold_prefix=True)
add_bullet("JavaScript ES6: Functioned as the crucial mechanism for executing browser-level DOM manipulation, successfully traversing complex HTML tables, and extracting embedded cell data arrays without direct API access.")
add_bullet("JSON (JavaScript Object Notation): Categorically served as the optimal intermediary serialization language allowing unstructured raw storage with rapid read-write iterations.")
add_bullet("Python & Pandas (Jupyter Notebooks): Leveraged extensively for its unparalleled vectorized algorithmic capabilities definitively required for cleaning strings, executing merges, and complex structural modifications.")
add_bullet("Microsoft Power Query / Power Pivot: Foundational for instantiating the robust ETL procedures strictly within the BI semantic layer, heavily optimizing ultimate memory footprints.")
add_bullet("Microsoft Power BI Desktop: The indispensable presentation hub utilized almost exclusively for mapping out the final interactive analytical architectures and reporting solutions.")
add_bullet("DAX (Data Analysis Expressions): The functional relational language specifically operated to materialize calculated aggregations encompassing multifaceted dynamic variables.")
doc.add_page_break()

# CHAPTER 4
add_heading('Chapter-4: Results and Discussion', level=1)

add_paragraph("Key observations derived from the study: ", is_bold_prefix=True)
add_paragraph("""The analysis prominently unraveled the severe limitations associated with rudimentary statistics when evaluating optimal team constructs. A major result illustrated that players showcasing seemingly moderate batting averages repeatedly exhibited substantially higher 'impact factors' when their strike rates, especially boundary frequencies, were cross-analyzed. The generated dashboards allowed direct visualization of these phenomenons, demonstrating that pure aggregate scoring fails significantly to represent situational utility. The pipeline successfully condensed voluminous unstructured historical HTML nodes into instantly accessible relational tables, underscoring the tremendous capability of end-to-end data automation.""")
add_paragraph("""Furthermore, an examination of specialized bowlers indicated that higher economy rates did not fundamentally compromise efficiency if associated seamlessly with incredibly high wicket capture ratios inside the 'death overs'. Visually contrasting variables permitted observers to pinpoint invaluable tactical contributors that otherwise went unnoticed when consulting traditional numeric sheets.""")

add_paragraph("Conceptual comparisons or analysis: ", is_bold_prefix=True)
add_paragraph("""A rigorous comparative analysis was enacted between the traditional qualitative team-building heuristic and the established quantitative dashboard methodology. Traditional methods often select players based on generalized archetypes (e.g., 'a reliable batsman' or 'a fast bowler'). Conversely, this study's methodology allowed hyper-specific, multi-parametric filtering. Roles were rigidly defined and individually evaluated; for example, 'Power Hitters' were quantitatively defined by lower-ball consumption and immense boundary proportions, effectively differentiating them from 'Anchors' who possessed high batting averages with conservative strike rates. The comparative results continually highlighted that data-backed squad generation minimized redundant player utilities and vastly elevated structural diversity within the team composition, confirming hypothesis outcomes proposed in initial scoping phases.""")

add_paragraph("Interpretation of diagrams, tables, or figures: ", is_bold_prefix=True)
add_paragraph("""Although explicit images cannot be structurally integrated directly inside this textual format, the categorical interpretation of the generated visual layers (as definitively conceptualized through Mock-Up.pptx and finalized in the PowerBI dashboards) dictates profound statistical storytelling. Scatter plot topologies associating strict strike rates versus cumulative scores explicitly segregated players along distinct tactical paradigms, enabling analysts to instantaneously identify outstanding statistical anomalies—defined heavily as the decisive 'match-winners'. 
Furthermore, heavily clustered bar metrics evaluating intricate bowler economy algorithms mapped sequentially against distinctive tournament phases underscored highly specific defensive athletes capable of completely stalling opponent scoring momentums during powerplays, providing invaluable nuance wholly absent in unformatted tabular matrices.""")

add_paragraph("Discussion on advantages, limitations, and insights gained: ", is_bold_prefix=True)
add_paragraph_with_prefix("Advantages: ", """A phenomenal advantage recognized during the seminar framework was the sheer scalability characterizing the systematic structure; identical extraction scripting and relational modeling protocols can be reapplied broadly to practically any sports archive dataset featuring negligible structural refactoring. The streamlined synergy between Pythonic wrangling and Power BI processing drastically truncates comprehensive analysis latency.""")
add_paragraph_with_prefix("Limitations: ", """Noticeable limitations inevitably persist. The fundamental vulnerability inherently remains the explicit dependency on standard, unchanging HTML DOM tags; abrupt platform alterations enacted by webmasters at ESPNCricinfo undoubtedly incapacitate the JavaScript extraction routines until manually recalibrated. Furthermore, while the current architecture efficiently processes historical parameters, it functionally isolates itself from vital external variables like atmospheric weather conditions or explicit pitch degradation variables which frequently govern real-world outcomes.""")
add_paragraph_with_prefix("Insights: ", """The most profound insight formulated directly reinforces the paradigm that contextualized parameters functionally eclipse accumulative variables. Context dictates actual utility. Accordingly, interactive business intelligence architectures perform overwhelmingly better at contextualizing abstract dimensions than any classical alternative.""")
doc.add_page_break()

# CHAPTER 5
add_heading('Chapter-5: Conclusion and Future Scope', level=1)

add_paragraph("Summary of the seminar work: ", is_bold_prefix=True)
add_paragraph("""The seminar efficiently encapsulated a modern technological approach regarding sports intelligence, specifically exploring analytical techniques applied to T20 cricket player metadata. By moving past theoretical principles, a highly functional, fully automated data pipeline was engineered. Commencing with JavaScript extraction operations, proceeding through complex Python transformations, and culminating inside a highly specialized Microsoft Power BI visualization ecosystem, the project produced clear, empirical parameters suitable for discovering the optimal starting lineup based entirely on multidimensional mathematical performances.""")
add_paragraph("""The analytical process successfully highlighted crucial performance denominators, definitively moving away from simplistic run tallies towards sophisticated evaluation tools like boundary frequencies and segmented phase impact. The end product effectively embodies the modern gold standard expected within competitive sports management scenarios.""")

add_paragraph("Major learning outcomes: ", is_bold_prefix=True)
add_paragraph("""Throughout the practical application of these technologies, profound operational proficiencies were established. The intricacies of cross-platform data handling—from the erratic schema of scraped HTML tables to the strict structural requirements of a Star Schema relational database—provided a masterclass in modern ETL challenges. Extensive education regarding handling null variables securely and executing functional DAX measures (incorporating filter contexts and row contexts) proved to be invaluable business intelligence lessons. Most crucially, translating raw algorithmic outputs into highly understandable graphical narratives for non-technical stakeholders was effectively mastered. This particular capability highlights a quintessential professional requirement bridging software engineering functionality to practical executive application.""")

add_paragraph("Conclusions drawn from the study: ", is_bold_prefix=True)
add_paragraph("""In conclusion, introducing rigorous quantitative analytics into sports administration offers unassailable tactical advantages. Qualitative estimations naturally incorporate human bias and cognitive limitations unable to evaluate massive cross-sections of data comprehensively. Advanced filtering enabled by dynamic parameter scoping directly mitigates these limitations, providing a clear roadmap distinguishing situational match-winners from simple accumulators. The structural stability of the developed pipeline highlights its supreme corporate value for franchise owners operating within restricted auction budgets, proving empirically that strategic insights generated by mathematical processing routinely outperform conventional analytical perspectives.""")

add_paragraph("Possible future developments, enhancements, or research directions: ", is_bold_prefix=True)
add_paragraph("""Future iterations of the architecture hold significant potential for progressive integration alongside predictive Machine Learning algorithms. Currently, the system functions strictly analyzing descriptive historical events via Power BI. Embedding sophisticated Python-based Scikit-Learn algorithms (ranging from Random Forest classification matrices to polynomial linear regressions) straight into the Business Intelligence structural foundations could successfully forecast precise player performance trajectories spanning entirely subsequent tournaments. 
Enhancements could aggressively pivot toward scraping real-time pitch conditions or historical ground physics constraints in attempt to normalize performance outputs according to locational severities. Implementing structural multi-variate correlations extending operational logic beyond individual statistics would fundamentally elevate this descriptive tool into a formidable, completely predictive franchise modeling framework.""")
doc.add_page_break()

add_heading('Professional Profile & Repository Details', level=1)

add_paragraph_with_prefix("GitHub Project repository link: \n", "https://github.com/tirup/data_analytics_cricket_players")

add_paragraph_with_prefix("LinkedIn Profile Link: \n", "https://www.linkedin.com/in/tirup/")

# Save the document
try:
    doc.save('C:/Users/tirup/Documents/projects/data analysticscicket  players/Seminar_Report_Cricket_Analytics.docx')
    print("Report saved successfully!")
except Exception as e:
    print(f"Error saving report: {e}")
