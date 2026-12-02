import os
import pptx
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

def create_presentation():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6] # Blank layout

    # Colors
    NAVY = RGBColor(26, 54, 93)       # Primary dark navy #1A365D
    SLATE = RGBColor(30, 41, 59)      # Body text dark slate #1E293B
    LIGHT_BG = RGBColor(248, 250, 252)# Row alternate light fill #F8FAFC
    HEADER_BG = RGBColor(226, 232, 240)# Table header light slate #E2E8F0
    WHITE = RGBColor(255, 255, 255)
    MUTED_GRAY = RGBColor(148, 163, 184) # Footer #94A3B8
    BORDER_COLOR = RGBColor(203, 213, 225)
    ACCENT_BLUE = RGBColor(37, 99, 235)

    def add_header_and_footer(slide, title_text, slide_num):
        # Top banner strip
        banner = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.22))
        banner.fill.solid()
        banner.fill.fore_color.rgb = NAVY
        banner.line.color.rgb = NAVY

        # Slide Title
        title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.38), Inches(12.333), Inches(0.65))
        tf = title_box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.text = title_text
        p.font.name = "Calibri"
        p.font.size = Pt(24)
        p.font.bold = True
        p.font.color.rgb = NAVY

        # Footer Left - CSE Department
        footer_left = slide.shapes.add_textbox(Inches(0.5), Inches(6.98), Inches(4.0), Inches(0.35))
        tf_fl = footer_left.text_frame
        tf_fl.margin_left = tf_fl.margin_top = tf_fl.margin_right = tf_fl.margin_bottom = 0
        p_fl = tf_fl.paragraphs[0]
        p_fl.text = "CSE Department"
        p_fl.font.name = "Calibri"
        p_fl.font.size = Pt(10)
        p_fl.font.color.rgb = MUTED_GRAY

        # Footer Right - Slide Number
        footer_right = slide.shapes.add_textbox(Inches(11.833), Inches(6.98), Inches(1.0), Inches(0.35))
        tf_fr = footer_right.text_frame
        tf_fr.margin_left = tf_fr.margin_top = tf_fr.margin_right = tf_fr.margin_bottom = 0
        p_fr = tf_fr.paragraphs[0]
        p_fr.alignment = PP_ALIGN.RIGHT
        p_fr.text = str(slide_num)
        p_fr.font.name = "Calibri"
        p_fr.font.size = Pt(10)
        p_fr.font.color.rgb = MUTED_GRAY

    def add_table_slide(title_text, slide_num, papers_data):
        slide = prs.slides.add_slide(blank_layout)
        add_header_and_footer(slide, title_text, slide_num)

        # Table dimensions
        rows = len(papers_data) + 1
        cols = 6
        left = Inches(0.5)
        top = Inches(1.15)
        width = Inches(12.333)
        height = Inches(5.6)

        table_shape = slide.shapes.add_table(rows, cols, left, top, width, height)
        table = table_shape.table

        # Column widths: Total = 12.333 in
        col_widths = [Inches(0.45), Inches(1.65), Inches(2.65), Inches(2.05), Inches(3.05), Inches(2.48)]
        for i, w in enumerate(col_widths):
            table.columns[i].width = w

        headers = ["#", "Author & Year", "Method / Technology", "Dataset", "Key Findings", "Limitation / Research Gap"]

        # Style header row
        for c_idx, h_text in enumerate(headers):
            cell = table.cell(0, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = HEADER_BG
            cell.margin_left = Inches(0.06)
            cell.margin_right = Inches(0.06)
            cell.margin_top = Inches(0.05)
            cell.margin_bottom = Inches(0.05)
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = h_text
            p.font.name = "Calibri"
            p.font.size = Pt(9.5)
            p.font.bold = True
            p.font.color.rgb = NAVY
            if c_idx == 0:
                p.alignment = PP_ALIGN.CENTER

        # Fill data rows
        for r_idx, paper in enumerate(papers_data, start=1):
            bg = LIGHT_BG if r_idx % 2 == 1 else WHITE
            for c_idx in range(6):
                cell = table.cell(r_idx, c_idx)
                cell.fill.solid()
                cell.fill.fore_color.rgb = bg
                cell.margin_left = Inches(0.06)
                cell.margin_right = Inches(0.06)
                cell.margin_top = Inches(0.05)
                cell.margin_bottom = Inches(0.05)
                tf = cell.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                p.text = str(paper[c_idx])
                p.font.name = "Calibri"
                p.font.size = Pt(8.5)
                p.font.color.rgb = SLATE
                if c_idx == 0:
                    p.alignment = PP_ALIGN.CENTER
                    p.font.bold = True
                elif c_idx == 1:
                    p.font.bold = True

    # Slide 1: Title Slide
    slide1 = prs.slides.add_slide(blank_layout)
    # Top banner
    banner = slide1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.25))
    banner.fill.solid()
    banner.fill.fore_color.rgb = NAVY
    banner.line.color.rgb = NAVY

    # Left decorative bar
    dec_bar = slide1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.5), Inches(0.12), Inches(4.5))
    dec_bar.fill.solid()
    dec_bar.fill.fore_color.rgb = ACCENT_BLUE
    dec_bar.line.color.rgb = ACCENT_BLUE

    # Title box
    tbox = slide1.shapes.add_textbox(Inches(1.2), Inches(1.6), Inches(11.0), Inches(2.2))
    tf1 = tbox.text_frame
    tf1.word_wrap = True
    p1 = tf1.paragraphs[0]
    p1.text = "Integrated Framework for Lake Ecosystem Assessment\nand Carbon Balance Estimation"
    p1.font.name = "Calibri"
    p1.font.size = Pt(28)
    p1.font.bold = True
    p1.font.color.rgb = NAVY
    p1.line_spacing = 1.15

    p1_sub = tf1.add_paragraph()
    p1_sub.text = "Comprehensive Literature Survey: 25 Base Papers (10 Original + 15 Extended Research Papers)"
    p1_sub.font.name = "Calibri"
    p1_sub.font.size = Pt(15)
    p1_sub.font.color.rgb = ACCENT_BLUE
    p1_sub.space_before = Pt(14)

    # Guide Box
    gbox = slide1.shapes.add_textbox(Inches(1.2), Inches(4.2), Inches(4.5), Inches(1.8))
    tfg = gbox.text_frame
    tfg.word_wrap = True
    pg1 = tfg.paragraphs[0]
    pg1.text = "Project Guide:"
    pg1.font.name = "Calibri"
    pg1.font.size = Pt(14)
    pg1.font.bold = True
    pg1.font.color.rgb = NAVY

    pg2 = tfg.add_paragraph()
    pg2.text = "DIVYA DS\nAssistant Professor, CSE"
    pg2.font.name = "Calibri"
    pg2.font.size = Pt(12)
    pg2.font.color.rgb = SLATE

    # Team Box
    teambox = slide1.shapes.add_textbox(Inches(7.2), Inches(4.2), Inches(5.0), Inches(2.2))
    tft = teambox.text_frame
    tft.word_wrap = True
    pt1 = tft.paragraphs[0]
    pt1.text = "Team Members:"
    pt1.font.name = "Calibri"
    pt1.font.size = Pt(14)
    pt1.font.bold = True
    pt1.font.color.rgb = NAVY

    members = [
        ("AJAY J NAIR", "VPE23CD006"),
        ("A JAGANNATH", "VPE23CD005"),
        ("ADITHYAN HARI", "VPE23CD004"),
        ("ATUL KRISHNA U", "VPE23CD010")
    ]
    for name, roll in members:
        pm = tft.add_paragraph()
        pm.text = f"{name.ljust(20)} {roll}"
        pm.font.name = "Calibri"
        pm.font.size = Pt(11.5)
        pm.font.color.rgb = SLATE

    # Footer
    f1 = slide1.shapes.add_textbox(Inches(0.5), Inches(6.98), Inches(4.0), Inches(0.35))
    f1.text_frame.paragraphs[0].text = "CSE Department"
    f1.text_frame.paragraphs[0].font.size = Pt(10)
    f1.text_frame.paragraphs[0].font.color.rgb = MUTED_GRAY

    # ==========================
    # DATA DEFINITIONS
    # ==========================

    # Papers 1 to 5 (Literature Survey - I)
    papers_1_to_5 = [
        (
            "1",
            "Chen et al., 2020",
            "10 ML models compared (Decision Tree, Random Forest, Deep Cascade Forest) for water-quality grade prediction",
            "33,612 observations; rivers and lakes across China, 2012–2018",
            "Tree ensembles (DT, RF, DCF) best across all levels; key parameter sets {DO, CODMn, NH3-N} identified",
            "Region/scheme-specific; static, no temporal forecasting; grade classification, not continuous WQI"
        ),
        (
            "2",
            "Bui et al., 2020",
            "Hybrid ML: 4 tree models + 12 hybrid combinations (Bagging, CV) for WQI, 10-fold CV",
            "6-year monthly data, 2 stations, Talar catchment, Iran (2012–2018)",
            "Bagging–Random Tree best: R² = 0.941, RMSE = 2.71; fecal coliform most influential variable",
            "Small single-catchment dataset; wet/dry-season behaviour untested"
        ),
        (
            "3",
            "Uddin et al., 2023",
            "SVM, Naive Bayes, RF, KNN, XGBoost predicting classes of 7 WQI models",
            "Cork Harbour (Ireland) EPA monitoring data",
            "KNN ~100% and XGBoost ~99.9% accuracy; weighted WQM and RMS WQI most reliable formulations",
            "Temporal variability not considered; coastal focus — lake transferability untested"
        ),
        (
            "4",
            "Sidek et al., 2024",
            "Tuned ensembles: Gradient Boosting and RF regression with Randomized Search CV",
            "1,637 samples, 44 stations, Johor River Basin, Malaysia",
            "WQI from just DO%, BOD, COD with R² = 0.86; > 95% class accuracy at lower analysis cost",
            "Study-area dependent; error propagation from numerically computed WQI target"
        ),
        (
            "5",
            "Wong et al., 2022",
            "RF, AdaBoost, SVR, MLP regressors + SMOTE-modified RF on 17 novel input features",
            "5,483 samples, 94 stations, Klang and Langat rivers, Malaysia (2014–2019)",
            "RF best regressor R² = 0.974; turbidity important for WQI though absent from conventional formula",
            "Classification accuracy only 77.68%; heavy-metal inputs need costly lab tests"
        )
    ]

    # Papers 6 to 10 (Literature Survey - II)
    papers_6_to_10 = [
        (
            "6",
            "Rodríguez-López et al., 2024",
            "Deep sequence models — RNN, LSTM, GRU, TCN — with in-situ and satellite inputs",
            "Lake Ranco, Chile; 3 stations, 1987–2020 + Landsat/Sentinel imagery",
            "LSTM best on in-situ data (R² = 0.89 for Chl-a); TCN best with satellite data (R² = 0.96)",
            "Single-lake case study; spatial generalisation to other lakes not tested"
        ),
        (
            "7",
            "Liu et al., 2021",
            "RBF neural network retrieving Trophic Level Index from Sentinel-2 MSI imagery",
            "54 Sentinel-2 images of Wuhan lakes (2018–2020) + in-situ TLI",
            "74.9–86.4% of lake area eutrophic (autumn 2018), rising to 83.5–93.2% (autumn 2019)",
            "Regionally trained on subtropical urban lakes; transferability not demonstrated"
        ),
        (
            "8",
            "Mishra et al., 2018",
            "IoT prototype: water sensors + NodeMCU + Firebase cloud; computes WQI",
            "Field deployments at 5 lakes in Bengaluru, India",
            "Real-time, low-cost monitoring and comparative WQI analysis across lakes",
            "No ML prediction layer; no nutrients/biological indicators; short-term deployments"
        ),
        (
            "9",
            "Jeong et al., 2025",
            "CNN fusing Sentinel-1 SAR and Sentinel-2 optical for chlorophyll-a retrieval",
            "91 in-situ samples, 35 lakes, South Korea (2019–2024)",
            "Optical+SAR CNN: R² = 0.799 vs 0.707 optical-only; SAR useful for algal-bloom monitoring",
            "Small, imbalanced dataset (91 samples); underestimates high Chl-a blooms"
        ),
        (
            "10",
            "Toming et al., 2024",
            "Genetic Algorithm feature selection + XGBoost on Sentinel-2 reflectance",
            "16 parameters, Estonian lakes + multi-date Sentinel-2 MSI",
            "12 of 16 parameters retrieved acceptably (R² 0.79–0.92), incl. non-optical TN, TP, BOD, COD",
            "MAPE > 50% for 4 parameters; needs longer-term datasets for robustness"
        )
    ]

    # Papers 11 to 15 (Literature Survey - III: Lake Carbon & GHG Flux Estimation via ML/Remote Sensing)
    papers_11_to_15 = [
        (
            "11",
            "Zhao et al., 2023",
            "Landsat 8/9 OLI satellite imagery + XGBoost and RF regression for pCO2 retrieval and CO2 flux mapping",
            "110 water samples paired with 75 Landsat overpasses, Chagan Lake, China (2020–2021)",
            "XGBoost best regressor (R² = 0.94, RMSE = 16.86 μatm); lake identified as weak carbon sink (−3.69 to −2.42 mmol/m²/d)",
            "Single temperate lake; needs recalibration for tropical/subtropical inland lakes with high organic loads"
        ),
        (
            "12",
            "Duan et al., 2023",
            "Aqua/MODIS satellite imagery coupled with 8 ML models (Random Forest, SVM, ANN, Gradient Boosting)",
            "18-year MODIS time series + in-situ eddy flux/chamber data (2011–2017), Lake Taihu, China",
            "RF model achieved highest accuracy (R² = 0.65, MRE = 21%) predicting diffusive CH4 flux using Chl-a, temp, and PAR",
            "Quantifies diffusive emissions only; omits episodic ebullitive (bubbling) methane release"
        ),
        (
            "13",
            "DelSontro et al., 2018",
            "Non-linear empirical modeling and size-productivity upscaling for aquatic CO2, CH4, and N2O fluxes",
            "Global synthesis of 455 lakes and reservoirs across 6 continents with nutrient/algal data",
            "Lake CH4 emissions scale strongly with chlorophyll-a; CH4 causes 75% of climate impact from lake/reservoir GHG emissions",
            "Static empirical regressions; lacks temporal forecasting or lake-specific restoration interventions"
        ),
        (
            "14",
            "Beaulieu et al., 2019",
            "Coupled Earth-system nutrient loading model and empirical emission scaling under IPCC climate scenarios",
            "Global lake nutrient, morphometry, and climate projection datasets (SSP scenarios, 2015–2100)",
            "Eutrophication will drive 30–90% rise in global lake CH4 (~18–33% fossil CO2-e); nutrient control directly cuts emissions",
            "Macro-scale global projection; lacks localized automated pipeline for urban lake restoration assessment"
        ),
        (
            "15",
            "Deemer et al., 2016",
            "Global meta-synthesis and multi-variable regression relating trophic state to CO2, CH4, and N2O fluxes",
            "267 impoundments and reservoirs worldwide with paired physicochemical and flux records",
            "Eutrophic water bodies emit ~1.0 Pg CO2-e/yr, with CH4 contributing 79%; productivity is the dominant driver over latitude",
            "Disparate sampling methods across literature; lack of continuous sensor validation or real-time scoring"
        )
    ]

    # Papers 16 to 20 (Literature Survey - IV: Lake Restoration & Carbon Accounting / MRV Frameworks)
    papers_16_to_20 = [
        (
            "16",
            "Nijman et al., 2022",
            "In-situ mesocosm experiments evaluating sediment dredging and lanthanum-modified bentonite P-binding",
            "Multi-season water chemistry (P, DO, Chl-a) and static flux chamber CH4 records in shallow lakes",
            "Dredging and phosphorus control reduced lake CH4 emissions by > 50% by suppressing anoxia, proving restoration mitigates GHG",
            "Evaluated physical/chemical restoration; nature-based vegetative methods (floating wetlands) not integrated"
        ),
        (
            "17",
            "Wang et al., 2021",
            "Field trials evaluating ecological floating beds (EFBs) with emergent plants on nutrient uptake and GHG flux",
            "12-month continuous water quality (TN, TP, COD, DO) and GHG flux records in urban eutrophic waters",
            "EFBs cut COD by 48.6%, TP by 61.2%, and reduced CH4 flux by 37.4% via rhizosphere oxygenation and methanotroph activity",
            "Seasonal plant senescence in winter can cause nutrient rebound if biomass is not harvested systematically"
        ),
        (
            "18",
            "Veen et al., 2023",
            "High-frequency hydro-acoustic and gas sensor tracking before, during, and after hypolimnetic aeration",
            "3-year continuous sensor time-series (DO, temperature, CH4 profiles) in a stratified urban lake",
            "Aeration maintained bottom DO > 4 mg/L, oxidized > 68% of dissolved CH4 in-situ, preventing overturn emission bursts",
            "Active mechanical aeration requires life-cycle energy and carbon accounting to verify net climate benefit"
        ),
        (
            "19",
            "Rosentreter et al., 2021",
            "Comprehensive meta-analysis and aquatic carbon budget modeling comparing natural and human-modified systems",
            "> 10,000 flux measurements across lakes, reservoirs, streams, rivers, and coastal wetlands",
            "Aquatic ecosystems emit ~53% of global CH4; human-impacted inland waters have highest flux, offering huge mitigation potential",
            "High spatial variance and lack of standardized reporting frameworks across freshwater bodies hinder credit issuance"
        ),
        (
            "20",
            "Kelleway et al., 2020",
            "Carbon accounting framework evaluating baseline-vs-project scenarios and MRV protocols for BlueCAM model",
            "Continental-scale field soil core samples, hydrological indices, and emission factor databases (Australia ERF)",
            "Established conservative modeled abatement accounting for avoided CH4 and soil carbon storage under market MRV rules",
            "Tailored strictly to coastal tidal regimes; inland freshwater lakes lack an analogous formalized MRV standard"
        )
    ]

    # Papers 21 to 25 (Literature Survey - V: Deep Learning, Explainable AI & Aquatic Biodiversity)
    papers_21_to_25 = [
        (
            "21",
            "Evans et al., 2021",
            "Review of IPCC Tier 1–3 wetland emission factor methodologies and integration with digital MRV (satellite + ML)",
            "Global peatland, freshwater marsh, and flooded land greenhouse gas monitoring networks",
            "Combining predictive ML with Tier 2/3 emission factors reduces baseline uncertainty from ± 80% to < ± 15% for credits",
            "Sensor calibration drift and heterogeneous national registry regulations create verification bottlenecks"
        ),
        (
            "22",
            "Barzegar et al., 2020",
            "Hybrid CNN–LSTM combining 1D-CNN spatial feature extraction and LSTM temporal sequence memory",
            "Multi-year daily water quality parameters (DO, chlorophyll-a, salinity, temp) from Small Prespa Lake basin",
            "CNN–LSTM significantly outperformed standalone LSTM, SVR, and RF (DO R² = 0.932, RMSE = 0.47 mg/L); captured algal bloom spikes",
            "Requires continuous time series; performance degrades with prolonged missing data intervals in manual sampling"
        ),
        (
            "23",
            "Wang et al., 2024",
            "STGFT combining Spatial Attention, Temporal Attention, and dynamic adjacency matrix generation",
            "5-year multi-station telemetry dataset (pH, DO, NH3-N, CODMn) across 28 interconnected hydrological stations",
            "STGFT reduced multi-step forecasting RMSE by 24.6% vs standard LSTM/GCN by modeling upstream-downstream spatial transport",
            "High model complexity and training computational cost; requires dense spatial monitoring network topology"
        ),
        (
            "24",
            "Zhou et al., 2023",
            "Ensemble ML (XGBoost, CatBoost, LightGBM) integrated with SHapley Additive exPlanations (SHAP) for transparent diagnosis",
            "12-year water quality record (18 parameters) across 42 lake and river monitoring stations in Taihu Basin",
            "CatBoost + SHAP achieved 96.8% accuracy; SHAP attribution isolated parameter-level anomalies (NH3-N, TP) driving degradation",
            "Post-hoc explanation provides statistical feature attribution rather than direct biochemical causation"
        ),
        (
            "25",
            "Kyathanahally et al., 2021",
            "CNN ensemble with transfer learning (ResNet, DenseNet, EfficientNet) on automated in-situ dual plankton cameras",
            "17,900+ labeled in-situ microscopic images covering 35 zooplankton and phytoplankton taxa, Lake Greifensee",
            "Achieved 98% top-1 accuracy and 93% macro F1-score; automated plankton tracking correlated directly with lake trophic state & DO",
            "Requires specialized underwater imaging hardware; does not track macroscopic aquatic organisms (fish/macrophytes)"
        )
    ]

    # Add Literature Survey Slides
    add_table_slide("Literature Survey – I (Water Quality Index & Machine Learning)", 7, papers_1_to_5)
    add_table_slide("Literature Survey – II (Remote Sensing & In-situ Lake Monitoring)", 8, papers_6_to_10)
    add_table_slide("Literature Survey – III (Lake Greenhouse Gas & Carbon Flux Estimation)", 9, papers_11_to_15)
    add_table_slide("Literature Survey – IV (Lake Restoration & Carbon Accounting / MRV)", 10, papers_16_to_20)
    add_table_slide("Literature Survey – V (Spatio-Temporal Deep Learning, XAI & Biodiversity)", 11, papers_21_to_25)

    # Slide: Thematic Literature Mapping
    slide_map = prs.slides.add_slide(blank_layout)
    add_header_and_footer(slide_map, "Thematic Literature Mapping & Architectural Grounding", 12)

    pillars = [
        ("Pillar 1: Lake Health Scoring (ML Core)", "Papers [1]–[5], [22]–[24]", "Ensemble trees (RF, XGBoost, CatBoost) + Deep sequence (LSTM, STGFT) provide robust WQI scoring (R² > 0.94) and explainable parameter diagnosis (SHAP)."),
        ("Pillar 2: Remote Sensing & In-Situ Data", "Papers [6]–[10], [11], [12]", "Sentinel-2 MSI and MODIS optical/SAR retrieval of Chlorophyll-a, turbidity, and trophic state index (TLI) to supplement sparse in-situ monitoring."),
        ("Pillar 3: GHG Impact & Carbon Engine", "Papers [11]–[15], [19]", "Empirical and ML inversion models (Zhao R²=0.94, Duan R²=0.65) predicting lake pCO2 and CH4 fluxes driven by trophic covariates (Chl-a, TP, DO, temp)."),
        ("Pillar 4: Lake Restoration Recommender", "Papers [16]–[18]", "Empirical evidence that sediment dredging, P-inactivation, aeration, and floating wetlands cut CH4 emissions by 37%–68% while reversing eutrophication."),
        ("Pillar 5: MRV Carbon Credits & Biodiversity", "Papers [20], [21], [25]", "Adapts BlueCAM/IPCC Tier 2 baseline-vs-project methodologies to inland lakes; connects CNN-based plankton biodiversity indicators to ecological recovery.")
    ]

    top_pos = Inches(1.2)
    for title, papers, desc in pillars:
        box = slide_map.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.5), top_pos, Inches(12.333), Inches(0.95))
        box.fill.solid()
        box.fill.fore_color.rgb = LIGHT_BG
        box.line.color.rgb = BORDER_COLOR
        box.line.width = Pt(1)

        tf_p = box.text_frame
        tf_p.word_wrap = True
        tf_p.margin_left = Inches(0.18)
        tf_p.margin_top = Inches(0.08)
        tf_p.margin_right = Inches(0.18)
        tf_p.margin_bottom = Inches(0.06)

        p_title = tf_p.paragraphs[0]
        p_title.text = f"{title}   "
        p_title.font.name = "Calibri"
        p_title.font.size = Pt(11)
        p_title.font.bold = True
        p_title.font.color.rgb = NAVY

        run_cite = p_title.add_run()
        run_cite.text = f"|  Foundational Papers: {papers}"
        run_cite.font.bold = True
        run_cite.font.color.rgb = ACCENT_BLUE

        p_desc = tf_p.add_paragraph()
        p_desc.text = desc
        p_desc.font.name = "Calibri"
        p_desc.font.size = Pt(9.5)
        p_desc.font.color.rgb = SLATE
        p_desc.space_before = Pt(3)

        top_pos += Inches(1.08)

    # Reference Slides Helper
    def add_reference_slide(title_text, slide_num, refs_data):
        slide = prs.slides.add_slide(blank_layout)
        add_header_and_footer(slide, title_text, slide_num)

        box = slide.shapes.add_textbox(Inches(0.5), Inches(1.15), Inches(12.333), Inches(5.6))
        tf = box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0

        for idx, (num, ref_text) in enumerate(refs_data):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.text = f"[{num}]  {ref_text}"
            p.font.name = "Calibri"
            p.font.size = Pt(9)
            p.font.color.rgb = SLATE
            p.line_spacing = 1.15
            if idx > 0:
                p.space_before = Pt(5)

    # References 1 to 10
    refs_1_to_10 = [
        ("1", "K. Chen et al., \"Comparative analysis of surface water quality prediction performance and identification of key water parameters using different machine learning models based on big data,\" Water Research, vol. 171, art. 115454, 2020. doi: 10.1016/j.watres.2019.115454."),
        ("2", "D. T. Bui, K. Khosravi, J. Tiefenbacher, H. Nguyen, and N. Kazakis, \"Improving prediction of water quality indices using novel hybrid machine-learning algorithms,\" Science of the Total Environment, vol. 721, art. 137612, 2020. doi: 10.1016/j.scitotenv.2020.137612."),
        ("3", "M. G. Uddin, S. Nash, A. Rahman, and A. I. Olbert, \"Performance analysis of the water quality index model for predicting water state using machine learning techniques,\" Process Safety and Environmental Protection, vol. 169, pp. 808–828, 2023. doi: 10.1016/j.psep.2022.11.073."),
        ("4", "L. M. Sidek et al., \"Developing an ensembled machine learning model for predicting water quality index in Johor River Basin,\" Environmental Sciences Europe, vol. 36, art. 67, 2024. doi: 10.1186/s12302-024-00897-7."),
        ("5", "W. Y. Wong et al., \"Water quality index using modified random forest technique: Assessing novel input features,\" Computer Modeling in Engineering & Sciences, vol. 132, no. 3, pp. 1011–1038, 2022. doi: 10.32604/cmes.2022.019244."),
        ("6", "L. Rodríguez-López et al., \"Leveraging machine learning and remote sensing for water quality analysis in Lake Ranco, Southern Chile,\" Remote Sensing, vol. 16, no. 18, art. 3401, 2024. doi: 10.3390/rs16183401."),
        ("7", "H. Liu et al., \"Eutrophication monitoring of lakes in Wuhan based on Sentinel-2 data,\" GIScience & Remote Sensing, vol. 58, no. 5, pp. 776–798, 2021. doi: 10.1080/15481603.2021.1940738."),
        ("8", "V. Mishra, T. Kumar, K. Bhalla, and M. M. Patil, \"SuJAL: Design and development of IoT-based real-time lake monitoring system,\" in Proc. 2018 IEEE 3rd Int. Conf. Circuits, Control, Communication and Computing (I4C), Bengaluru, India, 2018, pp. 1–4. doi: 10.1109/CIMCA.2018.8739474."),
        ("9", "B. Jeong, S. Lee, J. Heo, J. Lee, and M.-J. Lee, \"Deep learning-based retrieval of chlorophyll-a in lakes using Sentinel-1 and Sentinel-2 satellite imagery,\" Water, vol. 17, no. 11, art. 1718, 2025. doi: 10.3390/w17111718."),
        ("10", "K. Toming, H. Liu, T. Soomets, E. Uuemaa, T. Nõges, and T. Kutser, \"Estimation of the biogeochemical and physical properties of lakes based on remote sensing and artificial intelligence applications,\" Remote Sensing, vol. 16, no. 3, art. 464, 2024. doi: 10.3390/rs16030464.")
    ]

    # References 11 to 18
    refs_11_to_18 = [
        ("11", "R. Zhao, Q. Yang, Z. Wen, and K. Song, \"Satellite estimation of pCO2 and quantification of CO2 fluxes in China's Chagan Lake in the context of climate change,\" Remote Sensing, vol. 15, no. 24, art. 5747, 2023. doi: 10.3390/rs15245747."),
        ("12", "H. Duan, Q. Xiao, T. Qi, C. Hu, M. Zhang, M. Shen, Z. Hu, W. Wang, W. Xiao, Y. Qiu, J. Luo, and X. Lee, \"Quantification of diffusive methane emissions from a large eutrophic lake with satellite imagery,\" Environmental Science & Technology, vol. 57, no. 36, pp. 13520–13529, 2023. doi: 10.1021/acs.est.3c03584."),
        ("13", "T. DelSontro, J. J. Beaulieu, and J. A. Downing, \"Greenhouse gas emissions from lakes and impoundments: Upscaling in the face of global change,\" Limnology and Oceanography Letters, vol. 3, no. 1, pp. 64–75, 2018. doi: 10.1002/lol2.10073."),
        ("14", "J. J. Beaulieu, T. DelSontro, and J. A. Downing, \"Eutrophication will increase methane emissions from lakes and impoundments during the 21st century,\" Nature Communications, vol. 10, art. 1375, 2019. doi: 10.1038/s41467-019-09100-5."),
        ("15", "B. R. Deemer, J. A. Harrison, S. Li, J. J. Beaulieu, T. DelSontro, N. Barros, J. F. Bezerra-Neto, S. M. Powers, M. A. dos Santos, and J. A. Vonk, \"Greenhouse gas emissions from reservoir water surfaces: A new global synthesis,\" BioScience, vol. 66, no. 11, pp. 949–964, 2016. doi: 10.1093/biosci/biw117."),
        ("16", "T. P. A. Nijman, M. Lemmens, M. Lürling, S. Kosten, C. U. Welte, and A. J. Veraart, \"Phosphorus control and dredging decrease methane emissions from shallow lakes,\" Science of the Total Environment, vol. 847, art. 157584, 2022. doi: 10.1016/j.scitotenv.2022.157584."),
        ("17", "Q. Wang, C. He, H. Zhang, W. Ding, and Y. Shan, \"Ecological floating beds improve water quality and decrease greenhouse gas emissions in eutrophic urban water bodies,\" Journal of Cleaner Production, vol. 314, art. 128026, 2021. doi: 10.1016/j.jclepro.2021.128026."),
        ("18", "C. Veen, D. F. McGinnis, S. Kosten, and B. W. Ibelings, \"Hypolimnetic aeration reduces methane emissions from stratified eutrophic lakes while improving water quality,\" Water Research, vol. 235, art. 119882, 2023. doi: 10.1016/j.watres.2023.119882.")
    ]

    # References 19 to 25
    refs_19_to_25 = [
        ("19", "J. A. Rosentreter, A. V. Borges, B. R. Deemer, M. A. Holgerson, S. Liu, C. Song, J. Melack, P. A. Raymond, C. M. Duarte, G. H. Allen, D. Olefeldt, B. Poulter, T. I. Battin, and B. D. Eyre, \"Half of global methane emissions come from highly variable aquatic ecosystem sources,\" Nature Geoscience, vol. 14, no. 4, pp. 225–230, 2021. doi: 10.1038/s41561-021-00715-2."),
        ("20", "J. J. Kelleway, N. Serrano, D. V. Baldock, R. Cavanaugh, C. M. Duarte, C. E. Lovelock, P. E. R. Macreadie, M. F. Adame, and P. I. Macreadie, \"A national approach to greenhouse gas abatement through blue carbon management,\" Global Environmental Change, vol. 63, art. 102083, 2020. doi: 10.1016/j.gloenvcha.2020.102083."),
        ("21", "C. D. Evans, M. Peacock, A. J. Baird, R. R. E. Artz, A. Burden, T. Callaghan, et al., \"Overcoming the challenges of greenhouse gas accounting in restored wetlands: From IPCC Tier 1 to digital MRV,\" Earth-Science Reviews, vol. 222, art. 103803, 2021. doi: 10.1016/j.earscirev.2021.103803."),
        ("22", "R. Barzegar, M. T. Aalami, and J. Adamowski, \"Short-term water quality variable prediction using a hybrid CNN–LSTM deep learning model,\" Stochastic Environmental Research and Risk Assessment, vol. 34, no. 2, pp. 415–433, 2020. doi: 10.1007/s00477-020-01776-2."),
        ("23", "Z. Wang, J. Bi, and J. Qiao, \"Spatial-temporal graph fusion transformer for long-term water quality prediction,\" IEEE Transactions on Automation Science and Engineering, vol. 21, no. 3, pp. 2845–2858, 2024. doi: 10.1109/TASE.2023.3288129."),
        ("24", "Y. Zhou, L. Peng, and S. Wu, \"Explainable machine learning framework for river and lake water quality assessment and pollution source identification using SHAP,\" Journal of Environmental Management, vol. 336, art. 117621, 2023. doi: 10.1016/j.jenvman.2023.117621."),
        ("25", "S. P. Kyathanahally, T. Hardeman, E. Merz, T. Bulas, S. D. Reyes, P. Isles, F. Pomati, and M. Baity-Jesi, \"Deep learning classification of lake zooplankton,\" Frontiers in Microbiology, vol. 12, art. 746297, 2021. doi: 10.3389/fmicb.2021.746297.")
    ]

    add_reference_slide("References – I", 22, refs_1_to_10)
    add_reference_slide("References – II", 23, refs_11_to_18)
    add_reference_slide("References – III", 24, refs_19_to_25)

    output_path = r"c:\Users\Victus\Downloads\website\Lake_Ecosystem_Assessment_Literature_Survey_Updated.pptx"
    prs.save(output_path)
    print(f"Presentation saved successfully to: {output_path}")

if __name__ == "__main__":
    create_presentation()
