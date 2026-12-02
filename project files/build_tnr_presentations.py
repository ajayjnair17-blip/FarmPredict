import os
import pptx
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

def build_presentations():
    # Typography & Colors: Formal Academic (Times New Roman, 100% Black Text, No Colored Letters)
    FONT_NAME = "Times New Roman"
    BLACK = RGBColor(0, 0, 0)
    HEADER_FILL = RGBColor(235, 238, 242)   # Clean subtle gray header fill
    ROW_ALT_FILL = RGBColor(250, 250, 250)  # Very subtle alternating row
    WHITE = RGBColor(255, 255, 255)
    BORDER_COLOR = RGBColor(160, 160, 160)  # Neutral border
    TOP_BAR_COLOR = RGBColor(30, 41, 59)    # Elegant neutral dark bar or clean slate

    def add_chrome(slide, title_text, slide_num):
        # Top rule line / bar
        top_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(0.2), Inches(12.333), Inches(0.04))
        top_line.fill.solid()
        top_line.fill.fore_color.rgb = BLACK
        top_line.line.color.rgb = BLACK

        # Slide Title
        tbox = slide.shapes.add_textbox(Inches(0.5), Inches(0.35), Inches(12.333), Inches(0.65))
        tf = tbox.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.text = title_text
        p.font.name = FONT_NAME
        p.font.size = Pt(22)
        p.font.bold = True
        p.font.color.rgb = BLACK

        # Bottom rule line
        bot_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(6.92), Inches(12.333), Inches(0.02))
        bot_line.fill.solid()
        bot_line.fill.fore_color.rgb = BORDER_COLOR
        bot_line.line.color.rgb = BORDER_COLOR

        # Footer Left
        fl = slide.shapes.add_textbox(Inches(0.5), Inches(6.98), Inches(4.0), Inches(0.35))
        tf_l = fl.text_frame
        tf_l.margin_left = tf_l.margin_top = tf_l.margin_right = tf_l.margin_bottom = 0
        p_l = tf_l.paragraphs[0]
        p_l.text = "CSE Department"
        p_l.font.name = FONT_NAME
        p_l.font.size = Pt(10)
        p_l.font.color.rgb = BLACK

        # Footer Right
        fr = slide.shapes.add_textbox(Inches(11.833), Inches(6.98), Inches(1.0), Inches(0.35))
        tf_r = fr.text_frame
        tf_r.margin_left = tf_r.margin_top = tf_r.margin_right = tf_r.margin_bottom = 0
        p_r = tf_r.paragraphs[0]
        p_r.alignment = PP_ALIGN.RIGHT
        p_r.text = str(slide_num)
        p_r.font.name = FONT_NAME
        p_r.font.size = Pt(10)
        p_r.font.color.rgb = BLACK

    def add_table_slide(prs, title_text, slide_num, papers_data):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        add_chrome(slide, title_text, slide_num)

        rows = len(papers_data) + 1
        cols = 6
        table_shape = slide.shapes.add_table(rows, cols, Inches(0.5), Inches(1.15), Inches(12.333), Inches(5.6))
        table = table_shape.table

        col_widths = [Inches(0.45), Inches(1.65), Inches(2.65), Inches(2.05), Inches(3.05), Inches(2.48)]
        for i, w in enumerate(col_widths):
            table.columns[i].width = w

        headers = ["#", "Author & Year", "Method / Technology", "Dataset", "Key Findings", "Limitation / Research Gap"]
        for c_idx, h_text in enumerate(headers):
            cell = table.cell(0, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = HEADER_FILL
            cell.margin_left = Inches(0.06)
            cell.margin_right = Inches(0.06)
            cell.margin_top = Inches(0.05)
            cell.margin_bottom = Inches(0.05)
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = h_text
            p.font.name = FONT_NAME
            p.font.size = Pt(9.5)
            p.font.bold = True
            p.font.color.rgb = BLACK
            if c_idx == 0:
                p.alignment = PP_ALIGN.CENTER

        for r_idx, paper in enumerate(papers_data, start=1):
            bg = ROW_ALT_FILL if r_idx % 2 == 1 else WHITE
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
                p.font.name = FONT_NAME
                p.font.size = Pt(8.5)
                p.font.color.rgb = BLACK
                if c_idx == 0:
                    p.alignment = PP_ALIGN.CENTER
                    p.font.bold = True
                elif c_idx == 1:
                    p.font.bold = True

    def add_reference_slide(prs, title_text, slide_num, refs_data):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        add_chrome(slide, title_text, slide_num)
        box = slide.shapes.add_textbox(Inches(0.8), Inches(1.2), Inches(11.7), Inches(5.5))
        tf = box.text_frame
        tf.word_wrap = True
        for idx, (num, ref_text) in enumerate(refs_data):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.text = f"[{num}]  {ref_text}"
            p.font.name = FONT_NAME
            p.font.size = Pt(9.5)
            p.font.color.rgb = BLACK
            p.line_spacing = 1.15
            if idx > 0:
                p.space_before = Pt(6)

    # ==========================
    # DATA DEFINITIONS
    # ==========================
    papers_1_to_5 = [
        ("1", "Chen et al., 2020", "10 ML models compared (Decision Tree, Random Forest, Deep Cascade Forest) for water-quality grade prediction", "33,612 observations; rivers and lakes across China, 2012–2018", "Tree ensembles (DT, RF, DCF) best across all levels; key parameter sets {DO, CODMn, NH3-N} identified", "Region/scheme-specific; static, no temporal forecasting; grade classification, not continuous WQI"),
        ("2", "Bui et al., 2020", "Hybrid ML: 4 tree models + 12 hybrid combinations (Bagging, CV) for WQI, 10-fold CV", "6-year monthly data, 2 stations, Talar catchment, Iran (2012–2018)", "Bagging–Random Tree best: R² = 0.941, RMSE = 2.71; fecal coliform most influential variable", "Small single-catchment dataset; wet/dry-season behaviour untested"),
        ("3", "Uddin et al., 2023", "SVM, Naive Bayes, RF, KNN, XGBoost predicting classes of 7 WQI models", "Cork Harbour (Ireland) EPA monitoring data", "KNN ~100% and XGBoost ~99.9% accuracy; weighted WQM and RMS WQI most reliable formulations", "Temporal variability not considered; coastal focus — lake transferability untested"),
        ("4", "Sidek et al., 2024", "Tuned ensembles: Gradient Boosting and RF regression with Randomized Search CV", "1,637 samples, 44 stations, Johor River Basin, Malaysia", "WQI from just DO%, BOD, COD with R² = 0.86; > 95% class accuracy at lower analysis cost", "Study-area dependent; error propagation from numerically computed WQI target"),
        ("5", "Wong et al., 2022", "RF, AdaBoost, SVR, MLP regressors + SMOTE-modified RF on 17 novel input features", "5,483 samples, 94 stations, Klang and Langat rivers, Malaysia (2014–2019)", "RF best regressor R² = 0.974; turbidity important for WQI though absent from conventional formula", "Classification accuracy only 77.68%; heavy-metal inputs need costly lab tests")
    ]

    papers_6_to_10 = [
        ("6", "Rodríguez-López et al., 2024", "Deep sequence models — RNN, LSTM, GRU, TCN — with in-situ and satellite inputs", "Lake Ranco, Chile; 3 stations, 1987–2020 + Landsat/Sentinel imagery", "LSTM best on in-situ data (R² = 0.89 for Chl-a); TCN best with satellite data (R² = 0.96)", "Single-lake case study; spatial generalisation to other lakes not tested"),
        ("7", "Liu et al., 2021", "RBF neural network retrieving Trophic Level Index from Sentinel-2 MSI imagery", "54 Sentinel-2 images of Wuhan lakes (2018–2020) + in-situ TLI", "74.9–86.4% of lake area eutrophic (autumn 2018), rising to 83.5–93.2% (autumn 2019)", "Regionally trained on subtropical urban lakes; transferability not demonstrated"),
        ("8", "Mishra et al., 2018", "IoT prototype: water sensors + NodeMCU + Firebase cloud; computes WQI", "Field deployments at 5 lakes in Bengaluru, India", "Real-time, low-cost monitoring and comparative WQI analysis across lakes", "No ML prediction layer; no nutrients/biological indicators; short-term deployments"),
        ("9", "Jeong et al., 2025", "CNN fusing Sentinel-1 SAR and Sentinel-2 optical for chlorophyll-a retrieval", "91 in-situ samples, 35 lakes, South Korea (2019–2024)", "Optical+SAR CNN: R² = 0.799 vs 0.707 optical-only; SAR useful for algal-bloom monitoring", "Small, imbalanced dataset (91 samples); underestimates high Chl-a blooms"),
        ("10", "Toming et al., 2024", "Genetic Algorithm feature selection + XGBoost on Sentinel-2 reflectance", "16 parameters, Estonian lakes + multi-date Sentinel-2 MSI", "12 of 16 parameters retrieved acceptably (R² 0.79–0.92), incl. non-optical TN, TP, BOD, COD", "MAPE > 50% for 4 parameters; needs longer-term datasets for robustness")
    ]

    papers_11_to_15 = [
        ("11", "Zhao et al., 2023", "Landsat 8/9 OLI satellite imagery + XGBoost and RF regression for pCO2 retrieval and CO2 flux mapping", "110 water samples paired with 75 Landsat overpasses, Chagan Lake, China (2020–2021)", "XGBoost best regressor (R² = 0.94, RMSE = 16.86 μatm); lake identified as weak carbon sink (−3.69 to −2.42 mmol/m²/d)", "Single temperate lake; needs recalibration for tropical/subtropical inland lakes with high organic loads"),
        ("12", "Duan et al., 2023", "Aqua/MODIS satellite imagery coupled with 8 ML models (Random Forest, SVM, ANN, Gradient Boosting)", "18-year MODIS time series + in-situ eddy flux/chamber data (2011–2017), Lake Taihu, China", "RF model achieved highest accuracy (R² = 0.65, MRE = 21%) predicting diffusive CH4 flux using Chl-a, temp, and PAR", "Quantifies diffusive emissions only; omits episodic ebullitive (bubbling) methane release"),
        ("13", "DelSontro et al., 2018", "Non-linear empirical modeling and size-productivity upscaling for aquatic CO2, CH4, and N2O fluxes", "Global synthesis of 455 lakes and reservoirs across 6 continents with nutrient/algal data", "Lake CH4 emissions scale strongly with chlorophyll-a; CH4 causes 75% of climate impact from lake/reservoir GHG emissions", "Static empirical regressions; lacks temporal forecasting or lake-specific restoration interventions"),
        ("14", "Beaulieu et al., 2019", "Coupled Earth-system nutrient loading model and empirical emission scaling under IPCC climate scenarios", "Global lake nutrient, morphometry, and climate projection datasets (SSP scenarios, 2015–2100)", "Eutrophication will drive 30–90% rise in global lake CH4 (~18–33% fossil CO2-e); nutrient control directly cuts emissions", "Macro-scale global projection; lacks localized automated pipeline for urban lake restoration assessment"),
        ("15", "Deemer et al., 2016", "Global meta-synthesis and multi-variable regression relating trophic state to CO2, CH4, and N2O fluxes", "267 impoundments and reservoirs worldwide with paired physicochemical and flux records", "Eutrophic water bodies emit ~1.0 Pg CO2-e/yr, with CH4 contributing 79%; productivity is the dominant driver over latitude", "Disparate sampling methods across literature; lack of continuous sensor validation or real-time scoring")
    ]

    papers_16_to_20 = [
        ("16", "Nijman et al., 2022", "In-situ mesocosm experiments evaluating sediment dredging and lanthanum-modified bentonite P-binding", "Multi-season water chemistry (P, DO, Chl-a) and static flux chamber CH4 records in shallow lakes", "Dredging and phosphorus control reduced lake CH4 emissions by > 50% by suppressing anoxia, proving restoration mitigates GHG", "Evaluated physical/chemical restoration; nature-based vegetative methods (floating wetlands) not integrated"),
        ("17", "Wang et al., 2021", "Field trials evaluating ecological floating beds (EFBs) with emergent plants on nutrient uptake and GHG flux", "12-month continuous water quality (TN, TP, COD, DO) and GHG flux records in urban eutrophic waters", "EFBs cut COD by 48.6%, TP by 61.2%, and reduced CH4 flux by 37.4% via rhizosphere oxygenation and methanotroph activity", "Seasonal plant senescence in winter can cause nutrient rebound if biomass is not harvested systematically"),
        ("18", "Veen et al., 2023", "High-frequency hydro-acoustic and gas sensor tracking before, during, and after hypolimnetic aeration", "3-year continuous sensor time-series (DO, temperature, CH4 profiles) in a stratified urban lake", "Aeration maintained bottom DO > 4 mg/L, oxidized > 68% of dissolved CH4 in-situ, preventing overturn emission bursts", "Active mechanical aeration requires life-cycle energy and carbon accounting to verify net climate benefit"),
        ("19", "Rosentreter et al., 2021", "Comprehensive meta-analysis and aquatic carbon budget modeling comparing natural and human-modified systems", "> 10,000 flux measurements across lakes, reservoirs, streams, rivers, and coastal wetlands", "Aquatic ecosystems emit ~53% of global CH4; human-impacted inland waters have highest flux, offering huge mitigation potential", "High spatial variance and lack of standardized reporting frameworks across freshwater bodies hinder credit issuance"),
        ("20", "Kelleway et al., 2020", "Carbon accounting framework evaluating baseline-vs-project scenarios and MRV protocols for BlueCAM model", "Continental-scale field soil core samples, hydrological indices, and emission factor databases (Australia ERF)", "Established conservative modeled abatement accounting for avoided CH4 and soil carbon storage under market MRV rules", "Tailored strictly to coastal tidal regimes; inland freshwater lakes lack an analogous formalized MRV standard")
    ]

    papers_21_to_25 = [
        ("21", "Evans et al., 2021", "Review of IPCC Tier 1–3 wetland emission factor methodologies and integration with digital MRV (satellite + ML)", "Global peatland, freshwater marsh, and flooded land greenhouse gas monitoring networks", "Combining predictive ML with Tier 2/3 emission factors reduces baseline uncertainty from ± 80% to < ± 15% for credits", "Sensor calibration drift and heterogeneous national registry regulations create verification bottlenecks"),
        ("22", "Barzegar et al., 2020", "Hybrid CNN–LSTM combining 1D-CNN spatial feature extraction and LSTM temporal sequence memory", "Multi-year daily water quality parameters (DO, chlorophyll-a, salinity, temp) from Small Prespa Lake basin", "CNN–LSTM significantly outperformed standalone LSTM, SVR, and RF (DO R² = 0.932, RMSE = 0.47 mg/L); captured algal bloom spikes", "Requires continuous time series; performance degrades with prolonged missing data intervals in manual sampling"),
        ("23", "Wang et al., 2024", "STGFT combining Spatial Attention, Temporal Attention, and dynamic adjacency matrix generation", "5-year multi-station telemetry dataset (pH, DO, NH3-N, CODMn) across 28 interconnected hydrological stations", "STGFT reduced multi-step forecasting RMSE by 24.6% vs standard LSTM/GCN by modeling upstream-downstream spatial transport", "High model complexity and training computational cost; requires dense spatial monitoring network topology"),
        ("24", "Zhou et al., 2023", "Ensemble ML (XGBoost, CatBoost, LightGBM) integrated with SHapley Additive exPlanations (SHAP) for transparent diagnosis", "12-year water quality record (18 parameters) across 42 lake and river monitoring stations in Taihu Basin", "CatBoost + SHAP achieved 96.8% accuracy; SHAP attribution isolated parameter-level anomalies (NH3-N, TP) driving degradation", "Post-hoc explanation provides statistical feature attribution rather than direct biochemical causation"),
        ("25", "Kyathanahally et al., 2021", "CNN ensemble with transfer learning (ResNet, DenseNet, EfficientNet) on automated in-situ dual plankton cameras", "17,900+ labeled in-situ microscopic images covering 35 zooplankton and phytoplankton taxa, Lake Greifensee", "Achieved 98% top-1 accuracy and 93% macro F1-score; automated plankton tracking correlated directly with lake trophic state & DO", "Requires specialized underwater imaging hardware; does not track macroscopic aquatic organisms (fish/macrophytes)")
    ]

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

    refs_19_to_25 = [
        ("19", "J. A. Rosentreter, A. V. Borges, B. R. Deemer, M. A. Holgerson, S. Liu, C. Song, J. Melack, P. A. Raymond, C. M. Duarte, G. H. Allen, D. Olefeldt, B. Poulter, T. I. Battin, and B. D. Eyre, \"Half of global methane emissions come from highly variable aquatic ecosystem sources,\" Nature Geoscience, vol. 14, no. 4, pp. 225–230, 2021. doi: 10.1038/s41561-021-00715-2."),
        ("20", "J. J. Kelleway, N. Serrano, D. V. Baldock, R. Cavanaugh, C. M. Duarte, C. E. Lovelock, P. E. R. Macreadie, M. F. Adame, and P. I. Macreadie, \"A national approach to greenhouse gas abatement through blue carbon management,\" Global Environmental Change, vol. 63, art. 102083, 2020. doi: 10.1016/j.gloenvcha.2020.102083."),
        ("21", "C. D. Evans, M. Peacock, A. J. Baird, R. R. E. Artz, A. Burden, T. Callaghan, et al., \"Overcoming the challenges of greenhouse gas accounting in restored wetlands: From IPCC Tier 1 to digital MRV,\" Earth-Science Reviews, vol. 222, art. 103803, 2021. doi: 10.1016/j.earscirev.2021.103803."),
        ("22", "R. Barzegar, M. T. Aalami, and J. Adamowski, \"Short-term water quality variable prediction using a hybrid CNN–LSTM deep learning model,\" Stochastic Environmental Research and Risk Assessment, vol. 34, no. 2, pp. 415–433, 2020. doi: 10.1007/s00477-020-01776-2."),
        ("23", "Z. Wang, J. Bi, and J. Qiao, \"Spatial-temporal graph fusion transformer for long-term water quality prediction,\" IEEE Transactions on Automation Science and Engineering, vol. 21, no. 3, pp. 2845–2858, 2024. doi: 10.1109/TASE.2023.3288129."),
        ("24", "Y. Zhou, L. Peng, and S. Wu, \"Explainable machine learning framework for river and lake water quality assessment and pollution source identification using SHAP,\" Journal of Environmental Management, vol. 336, art. 117621, 2023. doi: 10.1016/j.jenvman.2023.117621."),
        ("25", "S. P. Kyathanahally, T. Hardeman, E. Merz, T. Bulas, S. D. Reyes, P. Isles, F. Pomati, and M. Baity-Jesi, \"Deep learning classification of lake zooplankton,\" Frontiers in Microbiology, vol. 12, art. 746297, 2021. doi: 10.3389/fmicb.2021.746297.")
    ]

    # =========================================================================
    # BUILD MASTER FULL PRESENTATION (All 28 Slides, Times New Roman, Black Text)
    # =========================================================================
    prs_full = Presentation()
    prs_full.slide_width = Inches(13.333)
    prs_full.slide_height = Inches(7.5)
    layout = prs_full.slide_layouts[6]

    # 1. Title Slide
    s1 = prs_full.slides.add_slide(layout)
    top_bar = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(0.4), Inches(12.333), Inches(0.06))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = BLACK
    top_bar.line.color.rgb = BLACK

    tb1 = s1.shapes.add_textbox(Inches(0.8), Inches(1.2), Inches(11.7), Inches(2.2))
    tf1 = tb1.text_frame
    tf1.word_wrap = True
    p1 = tf1.paragraphs[0]
    p1.text = "Integrated Framework for Lake Ecosystem Assessment\nand Carbon Balance Estimation"
    p1.font.name = FONT_NAME
    p1.font.size = Pt(28)
    p1.font.bold = True
    p1.font.color.rgb = BLACK
    p1.line_spacing = 1.15

    sub1 = tf1.add_paragraph()
    sub1.text = "Project Review Presentation | Department of Computer Science and Engineering"
    sub1.font.name = FONT_NAME
    sub1.font.size = Pt(14)
    sub1.font.color.rgb = BLACK
    sub1.space_before = Pt(12)

    gb1 = s1.shapes.add_textbox(Inches(0.8), Inches(4.2), Inches(5.0), Inches(2.0))
    tfg = gb1.text_frame
    tfg.paragraphs[0].text = "Project Guide:"
    tfg.paragraphs[0].font.name = FONT_NAME
    tfg.paragraphs[0].font.size = Pt(14)
    tfg.paragraphs[0].font.bold = True
    tfg.paragraphs[0].font.color.rgb = BLACK
    pg2 = tfg.add_paragraph()
    pg2.text = "DIVYA DS\nAssistant Professor, CSE"
    pg2.font.name = FONT_NAME
    pg2.font.size = Pt(12)
    pg2.font.color.rgb = BLACK

    tmb = s1.shapes.add_textbox(Inches(7.2), Inches(4.2), Inches(5.3), Inches(2.2))
    tft = tmb.text_frame
    tft.paragraphs[0].text = "Team Members:"
    tft.paragraphs[0].font.name = FONT_NAME
    tft.paragraphs[0].font.size = Pt(14)
    tft.paragraphs[0].font.bold = True
    tft.paragraphs[0].font.color.rgb = BLACK
    members = [("AJAY J NAIR", "VPE23CD006"), ("A JAGANNATH", "VPE23CD005"), ("ADITHYAN HARI", "VPE23CD004"), ("ATUL KRISHNA U", "VPE23CD010")]
    for name, roll in members:
        pm = tft.add_paragraph()
        pm.text = f"{name.ljust(22)} {roll}"
        pm.font.name = FONT_NAME
        pm.font.size = Pt(12)
        pm.font.color.rgb = BLACK

    fl1 = s1.shapes.add_textbox(Inches(0.5), Inches(6.98), Inches(4.0), Inches(0.35))
    fl1.text_frame.paragraphs[0].text = "CSE Department"
    fl1.text_frame.paragraphs[0].font.name = FONT_NAME
    fl1.text_frame.paragraphs[0].font.size = Pt(10)
    fl1.text_frame.paragraphs[0].font.color.rgb = BLACK

    # 2. Problem Statement
    s2 = prs_full.slides.add_slide(layout)
    add_chrome(s2, "Problem Statement", 2)
    box2 = s2.shapes.add_textbox(Inches(0.8), Inches(1.35), Inches(11.7), Inches(5.2))
    tf2 = box2.text_frame
    tf2.word_wrap = True
    ps_points = [
        "1. Freshwater lakes maintain biodiversity, support ecosystems and regulate the carbon cycle.",
        "2. Increasing pollution, untreated waste and nutrient enrichment are reducing lake health.",
        "3. Degraded lakes release more CO2 and CH4, contributing significantly to global climate change.",
        "4. Current monitoring is manual, periodic and laboratory-dependent — slow and costly.",
        "5. Lake health, greenhouse-gas impact, carbon-credit potential and biodiversity are studied separately.",
        "6. Research gap: No AI-based tool that assesses lake health and connects it to carbon impact, credits and diversity in one platform."
    ]
    for i, pt_text in enumerate(ps_points):
        p = tf2.paragraphs[0] if i == 0 else tf2.add_paragraph()
        p.text = pt_text
        p.font.name = FONT_NAME
        p.font.size = Pt(14.5)
        p.font.color.rgb = BLACK
        p.line_spacing = 1.2
        if i > 0:
            p.space_before = Pt(12)
        if i == 5:
            p.font.bold = True

    # 3. Objectives
    s3 = prs_full.slides.add_slide(layout)
    add_chrome(s3, "Objectives", 3)
    box3 = s3.shapes.add_textbox(Inches(0.8), Inches(1.35), Inches(11.7), Inches(5.2))
    tf3 = box3.text_frame
    tf3.word_wrap = True
    obj_points = [
        "• Develop an ML model that predicts a lake health score from pH, DO, BOD, COD, turbidity, nutrients and temperature (target: >= 85% accuracy, R² >= 0.85).",
        "• Identify environmental risks from detected problems and generate suitable lake-restoration recommendations.",
        "• Estimate greenhouse-gas impact (CO2, CH4) before and after restoration and calculate potential CO2-equivalent reduction.",
        "• Determine potential carbon-credit quantity, subject to applicable carbon accounting, monitoring, verification and issuance requirements.",
        "• Present lake health, restoration advice, carbon impact, credits and biodiversity indicators on a web dashboard, with contribution tracking for participants."
    ]
    for i, pt_text in enumerate(obj_points):
        p = tf3.paragraphs[0] if i == 0 else tf3.add_paragraph()
        p.text = pt_text
        p.font.name = FONT_NAME
        p.font.size = Pt(14)
        p.font.color.rgb = BLACK
        p.line_spacing = 1.25
        if i > 0:
            p.space_before = Pt(14)

    # 4. Existing System
    s4 = prs_full.slides.add_slide(layout)
    add_chrome(s4, "Existing System", 4)
    box4 = s4.shapes.add_textbox(Inches(0.8), Inches(1.25), Inches(11.7), Inches(2.8))
    tf4 = box4.text_frame
    tf4.word_wrap = True
    es_points = [
        "1. Lake water quality is assessed through manual sampling and laboratory testing by pollution-control boards.",
        "2. Water Quality Index (WQI) values are computed manually, offline, from limited parameters.",
        "3. IoT-based pilot systems display live sensor data but have no ML prediction layer.",
        "4. Greenhouse-gas emission studies are research experiments on individual lakes, not operational tools.",
        "5. Restoration planning and carbon accounting are manual and disconnected from monitoring data."
    ]
    for i, pt_text in enumerate(es_points):
        p = tf4.paragraphs[0] if i == 0 else tf4.add_paragraph()
        p.text = pt_text
        p.font.name = FONT_NAME
        p.font.size = Pt(13)
        p.font.color.rgb = BLACK
        p.line_spacing = 1.15
        if i > 0:
            p.space_before = Pt(6)

    adv_box = s4.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(4.3), Inches(5.6), Inches(2.4))
    adv_box.fill.solid()
    adv_box.fill.fore_color.rgb = HEADER_FILL
    adv_box.line.color.rgb = BORDER_COLOR
    tf_adv = adv_box.text_frame
    tf_adv.word_wrap = True
    p_ah = tf_adv.paragraphs[0]
    p_ah.text = "Advantages:"
    p_ah.font.name = FONT_NAME
    p_ah.font.size = Pt(13)
    p_ah.font.bold = True
    p_ah.font.color.rgb = BLACK
    p_a1 = tf_adv.add_paragraph()
    p_a1.text = "• Reliable, standardised laboratory measurements.\n• Well-understood, regulatory-accepted workflow."
    p_a1.font.name = FONT_NAME
    p_a1.font.size = Pt(12)
    p_a1.font.color.rgb = BLACK
    p_a1.space_before = Pt(6)

    dis_box = s4.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.9), Inches(4.3), Inches(5.6), Inches(2.4))
    dis_box.fill.solid()
    dis_box.fill.fore_color.rgb = HEADER_FILL
    dis_box.line.color.rgb = BORDER_COLOR
    tf_dis = dis_box.text_frame
    tf_dis.word_wrap = True
    p_dh = tf_dis.paragraphs[0]
    p_dh.text = "Disadvantages:"
    p_dh.font.name = FONT_NAME
    p_dh.font.size = Pt(13)
    p_dh.font.bold = True
    p_dh.font.color.rgb = BLACK
    p_d1 = tf_dis.add_paragraph()
    p_d1.text = "• Slow and costly; sparse in time and space.\n• No automation, forecasting or unified health score.\n• Health, carbon and biodiversity assessed in isolation."
    p_d1.font.name = FONT_NAME
    p_d1.font.size = Pt(12)
    p_d1.font.color.rgb = BLACK
    p_d1.space_before = Pt(6)

    # 5. Proposed System
    s5 = prs_full.slides.add_slide(layout)
    add_chrome(s5, "Proposed System", 5)
    box5 = s5.shapes.add_textbox(Inches(0.8), Inches(1.25), Inches(11.7), Inches(5.4))
    tf5 = box5.text_frame
    tf5.word_wrap = True
    p_p1 = tf5.paragraphs[0]
    p_p1.text = "A centralized AI-based assessment workflow connecting:"
    p_p1.font.name = FONT_NAME
    p_p1.font.size = Pt(14)
    p_p1.font.color.rgb = BLACK

    p_wf = tf5.add_paragraph()
    p_wf.text = "Water-Quality Data  →  ML Model  →  Lake Health Score  →  Carbon Estimation  →  Web Dashboard"
    p_wf.font.name = FONT_NAME
    p_wf.font.size = Pt(14.5)
    p_wf.font.bold = True
    p_wf.font.color.rgb = BLACK
    p_wf.space_before = Pt(8)

    p_dt = tf5.add_paragraph()
    p_dt.text = "Workflow in detail:"
    p_dt.font.name = FONT_NAME
    p_dt.font.size = Pt(13)
    p_dt.font.bold = True
    p_dt.font.color.rgb = BLACK
    p_dt.space_before = Pt(10)

    p_dt2 = tf5.add_paragraph()
    p_dt2.text = "Pollution and nutrient data → ML model scores lake health → problems diagnosed → restoration recommendations generated → CO2/CH4 impact estimated before and after restoration → CO2-e reduction and credit potential calculated → results displayed on web dashboard."
    p_dt2.font.name = FONT_NAME
    p_dt2.font.size = Pt(12)
    p_dt2.font.color.rgb = BLACK
    p_dt2.space_before = Pt(4)

    p_tw = tf5.add_paragraph()
    p_tw.text = "The system will:"
    p_tw.font.name = FONT_NAME
    p_tw.font.size = Pt(13)
    p_tw.font.bold = True
    p_tw.font.color.rgb = BLACK
    p_tw.space_before = Pt(10)

    will_points = [
        "• Collect and prepare lake water-quality parameters (pH, DO, BOD, COD, turbidity, nutrients, temperature).",
        "• Detect abnormal parameters, estimate lake health and identify environmental risks.",
        "• Generate suitable restoration recommendations for the detected problems.",
        "• Estimate greenhouse-gas impact and CO2-equivalent reduction; flag potential carbon credits.",
        "• Present lake health, carbon impact, credits and biodiversity indicators on a web dashboard with contribution tracking."
    ]
    for wp in will_points:
        p = tf5.add_paragraph()
        p.text = wp
        p.font.name = FONT_NAME
        p.font.size = Pt(12)
        p.font.color.rgb = BLACK
        p.space_before = Pt(4)

    # 6. Existing vs Proposed System Table
    s6 = prs_full.slides.add_slide(layout)
    add_chrome(s6, "Existing vs Proposed System", 6)
    t6_shape = s6.shapes.add_table(7, 3, Inches(0.8), Inches(1.3), Inches(11.7), Inches(5.2))
    t6 = t6_shape.table
    t6.columns[0].width = Inches(2.2)
    t6.columns[1].width = Inches(4.75)
    t6.columns[2].width = Inches(4.75)

    comp_headers = ["Aspect", "Existing System", "Proposed System"]
    for c, h in enumerate(comp_headers):
        cell = t6.cell(0, c)
        cell.fill.solid()
        cell.fill.fore_color.rgb = HEADER_FILL
        p = cell.text_frame.paragraphs[0]
        p.text = h
        p.font.name = FONT_NAME
        p.font.bold = True
        p.font.size = Pt(11)
        p.font.color.rgb = BLACK

    comp_data = [
        ("Technology", "Manual sampling, lab tests and spreadsheets", "End-to-end AI pipeline: ML scoring, recommendations, carbon engine, web dashboard"),
        ("Accuracy / Insight", "Point-in-time lab values; human interpretation", "Model-validated health score with parameter-level diagnosis"),
        ("Automation", "None — every step manual, from sampling to reporting", "Automatic scoring, recommendations and carbon estimation"),
        ("Cost & Scale", "High per-test lab cost; scales poorly across lakes", "Reuses monitoring data; scales to many lakes at near-zero marginal cost"),
        ("Carbon Dimension", "Lake emissions not measured; no credit linkage", "CO2/CH4 impact and CO2-e reduction estimated; credit potential flagged"),
        ("User Participation", "None — citizens only file complaints", "Individuals and organisations track restoration contributions")
    ]
    for r, row in enumerate(comp_data, start=1):
        bg = ROW_ALT_FILL if r % 2 == 1 else WHITE
        for c in range(3):
            cell = t6.cell(r, c)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            p = cell.text_frame.paragraphs[0]
            p.text = row[c]
            p.font.name = FONT_NAME
            p.font.size = Pt(10)
            p.font.color.rgb = BLACK
            if c == 0:
                p.font.bold = True

    # 7 to 11. Five Literature Survey Slides (All 25 Papers, Times New Roman, Black Text)
    add_table_slide(prs_full, "Literature Survey – I", 7, papers_1_to_5)
    add_table_slide(prs_full, "Literature Survey – II", 8, papers_6_to_10)
    add_table_slide(prs_full, "Literature Survey – III (Lake Greenhouse Gas & Carbon Flux Estimation)", 9, papers_11_to_15)
    add_table_slide(prs_full, "Literature Survey – IV (Lake Restoration & Carbon Accounting / MRV)", 10, papers_16_to_20)
    add_table_slide(prs_full, "Literature Survey – V (Spatio-Temporal Deep Learning, XAI & Biodiversity)", 11, papers_21_to_25)

    # 12. Thematic Literature Mapping
    s12 = prs_full.slides.add_slide(layout)
    add_chrome(s12, "Thematic Literature Mapping & Architectural Grounding", 12)
    pillars = [
        ("Pillar 1: Lake Health Scoring (ML Core)", "Papers [1]–[5], [22]–[24]", "Ensemble trees (RF, XGBoost, CatBoost) + Deep sequence (LSTM, STGFT) provide robust WQI scoring (R² > 0.94) and explainable parameter diagnosis (SHAP)."),
        ("Pillar 2: Remote Sensing & In-Situ Data", "Papers [6]–[10], [11], [12]", "Sentinel-2 MSI and MODIS optical/SAR retrieval of Chlorophyll-a, turbidity, and trophic state index (TLI) to supplement sparse in-situ monitoring."),
        ("Pillar 3: GHG Impact & Carbon Engine", "Papers [11]–[15], [19]", "Empirical and ML inversion models (Zhao R²=0.94, Duan R²=0.65) predicting lake pCO2 and CH4 fluxes driven by trophic covariates (Chl-a, TP, DO, temp)."),
        ("Pillar 4: Lake Restoration Recommender", "Papers [16]–[18]", "Empirical evidence that sediment dredging, P-inactivation, aeration, and floating wetlands cut CH4 emissions by 37%–68% while reversing eutrophication."),
        ("Pillar 5: MRV Carbon Credits & Biodiversity", "Papers [20], [21], [25]", "Adapts BlueCAM/IPCC Tier 2 baseline-vs-project methodologies to inland lakes; connects CNN-based plankton biodiversity indicators to ecological recovery.")
    ]
    top_pos = Inches(1.2)
    for title, papers, desc in pillars:
        box = s12.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.5), top_pos, Inches(12.333), Inches(0.95))
        box.fill.solid()
        box.fill.fore_color.rgb = HEADER_FILL
        box.line.color.rgb = BORDER_COLOR
        box.line.width = Pt(1)
        tf_p = box.text_frame
        tf_p.word_wrap = True
        tf_p.margin_left = Inches(0.18)
        tf_p.margin_top = Inches(0.08)
        tf_p.margin_right = Inches(0.18)
        tf_p.margin_bottom = Inches(0.06)
        p_title = tf_p.paragraphs[0]
        p_title.text = f"{title}   |   Foundational Papers: {papers}"
        p_title.font.name = FONT_NAME
        p_title.font.size = Pt(11)
        p_title.font.bold = True
        p_title.font.color.rgb = BLACK
        p_desc = tf_p.add_paragraph()
        p_desc.text = desc
        p_desc.font.name = FONT_NAME
        p_desc.font.size = Pt(9.5)
        p_desc.font.color.rgb = BLACK
        p_desc.space_before = Pt(3)
        top_pos += Inches(1.08)

    # 13. Research Gap / Novelty
    s13 = prs_full.slides.add_slide(layout)
    add_chrome(s13, "Research Gap / Novelty", 13)
    box13 = s13.shapes.add_textbox(Inches(0.8), Inches(1.25), Inches(11.7), Inches(5.4))
    tf13 = box13.text_frame
    tf13.word_wrap = True
    p_gh = tf13.paragraphs[0]
    p_gh.text = "What is missing in existing research:"
    p_gh.font.name = FONT_NAME
    p_gh.font.size = Pt(14)
    p_gh.font.bold = True
    p_gh.font.color.rgb = BLACK
    gaps = [
        "• WQI prediction models are region-specific and static — no temporal forecasting or lake-focused validation.",
        "• GHG estimation is research-grade — single-lake studies, never operationalised as an end-to-end tool.",
        "• No carbon-credit methodology exists for inland lakes — BlueCAM-style methods cover only tidal coastal wetlands.",
        "• Biodiversity AI (plankton CNNs, fish detection) is never linked to lake health scores or carbon balance.",
        "• Restoration studies leave the health-vs-carbon trade-off unresolved; no system predicts both together."
    ]
    for g in gaps:
        p = tf13.add_paragraph()
        p.text = g
        p.font.name = FONT_NAME
        p.font.size = Pt(12)
        p.font.color.rgb = BLACK
        p.space_before = Pt(3)

    p_nh = tf13.add_paragraph()
    p_nh.text = "Novelty of the proposed project:"
    p_nh.font.name = FONT_NAME
    p_nh.font.size = Pt(14)
    p_nh.font.bold = True
    p_nh.font.color.rgb = BLACK
    p_nh.space_before = Pt(14)
    novs = [
        "• First integrated platform coupling lake health scoring, restoration advice, GHG impact estimation, carbon-credit potential and biodiversity tracking.",
        "• Diagnosed water-quality problems drive both the restoration recommendation and the CO2-e reduction estimate — a pathway no existing tool provides for lakes.",
        "• Explainable, parameter-level diagnosis, and a public dashboard where individuals and organisations track their contributions."
    ]
    for n in novs:
        p = tf13.add_paragraph()
        p.text = n
        p.font.name = FONT_NAME
        p.font.size = Pt(12)
        p.font.color.rgb = BLACK
        p.space_before = Pt(3)

    # 14. System Requirements
    s14 = prs_full.slides.add_slide(layout)
    add_chrome(s14, "System Requirements", 14)
    sw_box = s14.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(1.3), Inches(5.6), Inches(3.2))
    sw_box.fill.solid()
    sw_box.fill.fore_color.rgb = HEADER_FILL
    sw_box.line.color.rgb = BORDER_COLOR
    tf_sw = sw_box.text_frame
    tf_sw.word_wrap = True
    p = tf_sw.paragraphs[0]
    p.text = "Software Requirements"
    p.font.name = FONT_NAME
    p.font.size = Pt(13)
    p.font.bold = True
    p.font.color.rgb = BLACK
    sw_list = [
        "• Python — data processing and Machine Learning",
        "• Pandas + NumPy — data preparation and analysis",
        "• Scikit-learn, XGBoost, TensorFlow — ML model development",
        "• Flask / FastAPI — backend API",
        "• React / HTML-CSS-JavaScript — web dashboard",
        "• PostgreSQL / MongoDB — storage",
        "• Matplotlib / Plotly — visualisation"
    ]
    for sw in sw_list:
        p = tf_sw.add_paragraph()
        p.text = sw
        p.font.name = FONT_NAME
        p.font.size = Pt(11)
        p.font.color.rgb = BLACK
        p.space_before = Pt(3)

    hw_box = s14.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.9), Inches(1.3), Inches(5.6), Inches(3.2))
    hw_box.fill.solid()
    hw_box.fill.fore_color.rgb = HEADER_FILL
    hw_box.line.color.rgb = BORDER_COLOR
    tf_hw = hw_box.text_frame
    tf_hw.word_wrap = True
    p = tf_hw.paragraphs[0]
    p.text = "Hardware Requirements"
    p.font.name = FONT_NAME
    p.font.size = Pt(13)
    p.font.bold = True
    p.font.color.rgb = BLACK
    hw_list = [
        "• Processor: Intel i5 / equivalent or above",
        "• RAM: 8 GB minimum (16 GB recommended)",
        "• Storage: 256 GB+ SSD",
        "• Internet connection for APIs and hosting"
    ]
    for hw in hw_list:
        p = tf_hw.add_paragraph()
        p.text = hw
        p.font.name = FONT_NAME
        p.font.size = Pt(11)
        p.font.color.rgb = BLACK
        p.space_before = Pt(4)

    ds_box = s14.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(4.7), Inches(11.7), Inches(1.9))
    ds_box.fill.solid()
    ds_box.fill.fore_color.rgb = HEADER_FILL
    ds_box.line.color.rgb = BORDER_COLOR
    tf_ds = ds_box.text_frame
    tf_ds.word_wrap = True
    p = tf_ds.paragraphs[0]
    p.text = "Datasets & APIs"
    p.font.name = FONT_NAME
    p.font.size = Pt(13)
    p.font.bold = True
    p.font.color.rgb = BLACK
    ds_list = [
        "• CPCB / State PCB lake water-quality records; Kaggle water-quality datasets; published datasets from surveyed papers.",
        "• Sentinel-2 / Landsat imagery (Copernicus / USGS open APIs) for chlorophyll-a and turbidity.",
        "• IPCC greenhouse-gas emission-factor guidelines; weather APIs (OpenWeatherMap)."
    ]
    for d in ds_list:
        p = tf_ds.add_paragraph()
        p.text = d
        p.font.name = FONT_NAME
        p.font.size = Pt(11)
        p.font.color.rgb = BLACK
        p.space_before = Pt(3)

    # 15. Modular Architecture
    s15 = prs_full.slides.add_slide(layout)
    add_chrome(s15, "Modular Architecture", 15)
    inputs = [
        ("Lake Water-Quality Data\n(pH, DO, BOD, COD, Turbidity,\nNutrients, Temperature)", Inches(0.8), Inches(1.3), Inches(3.6)),
        ("Govt. Monitoring Data\n(CPCB / State PCB)\n+ IoT Sensors", Inches(4.8), Inches(1.3), Inches(3.6)),
        ("Remote Sensing Data\n(Sentinel-2 / Landsat:\nChl-a, Turbidity)", Inches(8.8), Inches(1.3), Inches(3.7))
    ]
    for text, l, t, w in inputs:
        b = s15.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, l, t, w, Inches(0.9))
        b.fill.solid()
        b.fill.fore_color.rgb = HEADER_FILL
        b.line.color.rgb = BORDER_COLOR
        tf = b.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = text
        p.font.name = FONT_NAME
        p.font.size = Pt(9.5)
        p.font.color.rgb = BLACK
        p.alignment = PP_ALIGN.CENTER

    bp = s15.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(2.45), Inches(11.7), Inches(0.6))
    bp.fill.solid()
    bp.fill.fore_color.rgb = HEADER_FILL
    bp.line.color.rgb = BORDER_COLOR
    p = bp.text_frame.paragraphs[0]
    p.text = "Data Preprocessing — cleaning · imputation · normalisation · feature engineering"
    p.font.name = FONT_NAME
    p.font.bold = True
    p.font.size = Pt(11)
    p.font.color.rgb = BLACK
    p.alignment = PP_ALIGN.CENTER

    bml = s15.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(3.3), Inches(11.7), Inches(0.6))
    bml.fill.solid()
    bml.fill.fore_color.rgb = HEADER_FILL
    bml.line.color.rgb = BORDER_COLOR
    p = bml.text_frame.paragraphs[0]
    p.text = "ML Core — Lake Health Score Model (Random Forest · XGBoost · LSTM)"
    p.font.name = FONT_NAME
    p.font.bold = True
    p.font.size = Pt(11)
    p.font.color.rgb = BLACK
    p.alignment = PP_ALIGN.CENTER

    engines = [
        ("Restoration\nRecommendation\nEngine", Inches(0.8)),
        ("GHG Impact Estimation\n(CO2, CH4 → CO2-e)\nbefore / after", Inches(3.8)),
        ("Carbon-Credit\nCalculator\n(MRV-aware)", Inches(6.8)),
        ("Biodiversity\nIndicator Module\n(Plankton / Trends)", Inches(9.8))
    ]
    for text, l in engines:
        b = s15.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, l, Inches(4.15), Inches(2.7), Inches(1.1))
        b.fill.solid()
        b.fill.fore_color.rgb = HEADER_FILL
        b.line.color.rgb = BORDER_COLOR
        tf = b.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = text
        p.font.name = FONT_NAME
        p.font.size = Pt(10)
        p.font.color.rgb = BLACK
        p.alignment = PP_ALIGN.CENTER

    bd = s15.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(5.5), Inches(11.7), Inches(0.65))
    bd.fill.solid()
    bd.fill.fore_color.rgb = HEADER_FILL
    bd.line.color.rgb = BORDER_COLOR
    p = bd.text_frame.paragraphs[0]
    p.text = "Web Dashboard — lake health · restoration advice · carbon impact · credits · biodiversity · contribution tracker"
    p.font.name = FONT_NAME
    p.font.bold = True
    p.font.size = Pt(11)
    p.font.color.rgb = BLACK
    p.alignment = PP_ALIGN.CENTER

    bu = s15.shapes.add_textbox(Inches(0.8), Inches(6.25), Inches(11.7), Inches(0.4))
    p = bu.text_frame.paragraphs[0]
    p.text = "Users: citizens and volunteers · NGOs and CSR teams · pollution-control boards · researchers"
    p.font.name = FONT_NAME
    p.font.size = Pt(10)
    p.font.color.rgb = BLACK
    p.alignment = PP_ALIGN.CENTER

    # 16. Module Description
    s16 = prs_full.slides.add_slide(layout)
    add_chrome(s16, "Module Description", 16)
    box16 = s16.shapes.add_textbox(Inches(0.8), Inches(1.25), Inches(11.7), Inches(5.4))
    tf16 = box16.text_frame
    tf16.word_wrap = True
    mods = [
        ("• Data Ingestion & Preprocessing — ", "collects and cleans water-quality parameters from datasets and the optional sensor kit; normalises and engineers features."),
        ("• Lake Health Scoring (ML Core) — ", "Random Forest, XGBoost and LSTM models produce a composite health score and risk class, with parameter-level diagnosis."),
        ("• Restoration Recommendation — ", "maps detected problems to suitable actions (aeration, sewage interception, constructed wetlands, nutrient-load reduction)."),
        ("• GHG Impact & Carbon-Credit Engine — ", "estimates CO2/CH4 impact in CO2-e before and after restoration; computes reduction and flags credit potential."),
        ("• Biodiversity Indicator Module — ", "relates improving water quality to expected biodiversity improvement and tracks the trend."),
        ("• Web Dashboard & Contribution Tracker — ", "presents all outputs; individuals and organisations log and track restoration contributions.")
    ]
    for i, (m_title, m_desc) in enumerate(mods):
        p = tf16.paragraphs[0] if i == 0 else tf16.add_paragraph()
        run1 = p.add_run()
        run1.text = m_title
        run1.font.name = FONT_NAME
        run1.font.bold = True
        run1.font.color.rgb = BLACK
        run2 = p.add_run()
        run2.text = m_desc
        run2.font.name = FONT_NAME
        run2.font.color.rgb = BLACK
        p.font.size = Pt(13)
        p.line_spacing = 1.2
        if i > 0:
            p.space_before = Pt(10)

    # 17. Methodology / Workflow
    s17 = prs_full.slides.add_slide(layout)
    add_chrome(s17, "Methodology / Workflow", 17)
    box17 = s17.shapes.add_textbox(Inches(0.8), Inches(1.25), Inches(11.7), Inches(5.4))
    tf17 = box17.text_frame
    tf17.word_wrap = True
    wf_steps = [
        "1. Receive lake water-quality parameters: pH, DO, BOD, COD, turbidity, nutrients and temperature.",
        "2. Preprocess and combine input data (cleaning, imputation, normalisation, feature engineering, SMOTE).",
        "3. ML model computes lake health score and detects abnormal parameters and risks.",
        "4. Diagnose detected problems and generate suitable restoration recommendations.",
        "5. Estimate CO2/CH4 impact (CO2-e) for current state and expected post-restoration state.",
        "6. Calculate potential CO2-e reduction and carbon-credit quantity (MRV-aware).",
        "7. Evaluate biodiversity indicators against improving health score.",
        "8. Display results on the web dashboard and update contribution tracker."
    ]
    for i, step in enumerate(wf_steps):
        p = tf17.paragraphs[0] if i == 0 else tf17.add_paragraph()
        p.text = step
        p.font.name = FONT_NAME
        p.font.size = Pt(13.5)
        p.font.color.rgb = BLACK
        p.line_spacing = 1.2
        if i > 0:
            p.space_before = Pt(8)

    # 18. Complex Problem to be Addressed
    s18 = prs_full.slides.add_slide(layout)
    add_chrome(s18, "Complex Problem to be Addressed", 18)
    box18 = s18.shapes.add_textbox(Inches(0.8), Inches(1.25), Inches(11.7), Inches(5.4))
    tf18 = box18.text_frame
    tf18.word_wrap = True
    complex_pts = [
        ("• Multi-domain integration — ", "hydrochemistry, atmospheric-science emission factors, carbon-market rules and biodiversity ecology must work in one consistent system."),
        ("• Indirect GHG estimation — ", "CO2/CH4 flux has no direct signal in routine water-quality data; emissions must be inferred from covariates (Chl-a, temperature, nutrients), an ill-posed, high-uncertainty inversion."),
        ("• Counterfactual modelling — ", "estimating the post-restoration state means predicting a lake that does not yet exist, with compounding ecological uncertainty."),
        ("• Data constraints — ", "Indian lake datasets are sparse, imbalanced across health classes and seasonally biased; cross-lake generalisation is an open problem."),
        ("• Credit quantification under MRV — ", "carbon credits demand conservative, verifiable baselines; no lake methodology exists, so assumptions must be encoded explicitly."),
        ("• Scale vs latency — ", "ensemble + LSTM inference for many lakes within a responsive dashboard, with periodic retraining.")
    ]
    for i, (cp_title, cp_desc) in enumerate(complex_pts):
        p = tf18.paragraphs[0] if i == 0 else tf18.add_paragraph()
        run1 = p.add_run()
        run1.text = cp_title
        run1.font.name = FONT_NAME
        run1.font.bold = True
        run1.font.color.rgb = BLACK
        run2 = p.add_run()
        run2.text = cp_desc
        run2.font.name = FONT_NAME
        run2.font.color.rgb = BLACK
        p.font.size = Pt(12)
        p.line_spacing = 1.2
        if i > 0:
            p.space_before = Pt(8)

    # 19. Proposed Technology / Algorithms
    s19 = prs_full.slides.add_slide(layout)
    add_chrome(s19, "Proposed Technology / Algorithms", 19)
    box19 = s19.shapes.add_textbox(Inches(0.8), Inches(1.25), Inches(11.7), Inches(5.4))
    tf19 = box19.text_frame
    tf19.word_wrap = True
    p_th = tf19.paragraphs[0]
    p_th.text = "Selected algorithms and justification:"
    p_th.font.name = FONT_NAME
    p_th.font.size = Pt(14)
    p_th.font.bold = True
    p_th.font.color.rgb = BLACK
    tech_pts = [
        ("• Random Forest — ", "robust ensemble for tabular water-quality data; top WQI performer in literature (R² up to 0.97); provides feature importance for explainable diagnosis."),
        ("• XGBoost — ", "gradient boosting; best-in-class accuracy on WQI classes (~99.9%) and lake pCO2 retrieval (R² = 0.94)."),
        ("• LSTM (Deep Learning) — ", "captures temporal water-quality dynamics; best in-situ model on Lake Ranco (R² = 0.89); used for forecasting and before/after simulation."),
        ("• SMOTE — ", "handles imbalanced health-risk classes, a documented failure mode in prior WQI work."),
        ("• Hybrid rule + ML recommender — ", "expert rules map diagnosed anomalies to restoration actions, refined by outcome data."),
        ("• IPCC-aligned emission factors — ", "for CO2-e estimation and conservative, BlueCAM-style baseline-vs-project credit accounting.")
    ]
    for cp_title, cp_desc in tech_pts:
        p = tf19.add_paragraph()
        run1 = p.add_run()
        run1.text = cp_title
        run1.font.name = FONT_NAME
        run1.font.bold = True
        run1.font.color.rgb = BLACK
        run2 = p.add_run()
        run2.text = cp_desc
        run2.font.name = FONT_NAME
        run2.font.color.rgb = BLACK
        p.font.size = Pt(12)
        p.space_before = Pt(8)

    # 20. Dataset / Data Collection Plan
    s20 = prs_full.slides.add_slide(layout)
    add_chrome(s20, "Dataset / Data Collection Plan", 20)
    box20 = s20.shapes.add_textbox(Inches(0.8), Inches(1.25), Inches(11.7), Inches(5.4))
    tf20 = box20.text_frame
    tf20.word_wrap = True
    p_s = tf20.paragraphs[0]
    p_s.text = "Sources:"
    p_s.font.name = FONT_NAME
    p_s.font.bold = True
    p_s.font.size = Pt(13)
    p_s.font.color.rgb = BLACK
    s_pts = [
        "• CPCB / State PCB lake monitoring records (India); Kaggle lake and river water-quality datasets.",
        "• Published datasets from surveyed papers (e.g. 33,612-sample China dataset; 1,637-sample Johor Basin dataset).",
        "• Optional field pilot: IoT sensor kit on a local lake; Sentinel-2 / Landsat imagery for Chl-a and turbidity."
    ]
    for sp in s_pts:
        p = tf20.add_paragraph()
        p.text = sp
        p.font.name = FONT_NAME
        p.font.size = Pt(11)
        p.font.color.rgb = BLACK
        p.space_before = Pt(2)

    p_a = tf20.add_paragraph()
    p_a.text = "Attributes & sample size:"
    p_a.font.name = FONT_NAME
    p_a.font.bold = True
    p_a.font.size = Pt(13)
    p_a.font.color.rgb = BLACK
    p_a.space_before = Pt(10)
    a_pts = [
        "• pH, DO, BOD, COD, turbidity, total N, total P, temperature, TDS/conductivity (+ Chl-a where available); supporting: season, location, land use.",
        "• Plan: 3,000–5,000+ labelled records across multiple lakes; 80:20 train-test split with a cross-lake validation hold-out."
    ]
    for ap in a_pts:
        p = tf20.add_paragraph()
        p.text = ap
        p.font.name = FONT_NAME
        p.font.size = Pt(11)
        p.font.color.rgb = BLACK
        p.space_before = Pt(2)

    p_e = tf20.add_paragraph()
    p_e.text = "Preprocessing & ethics:"
    p_e.font.name = FONT_NAME
    p_e.font.bold = True
    p_e.font.size = Pt(13)
    p_e.font.color.rgb = BLACK
    p_e.space_before = Pt(10)
    e_pts = [
        "• Missing-value imputation, outlier removal, normalisation, SMOTE for class imbalance, feature engineering.",
        "• Only public / open-licence data; no personal data; contribution tracker stores voluntary activity logs with consent.",
        "• Carbon estimates are indicative and clearly labelled as subject to MRV before any credit claim."
    ]
    for ep in e_pts:
        p = tf20.add_paragraph()
        p.text = ep
        p.font.name = FONT_NAME
        p.font.size = Pt(11)
        p.font.color.rgb = BLACK
        p.space_before = Pt(2)

    # 21. Performance Evaluation Metrics
    s21 = prs_full.slides.add_slide(layout)
    add_chrome(s21, "Performance Evaluation Metrics", 21)
    box21 = s21.shapes.add_textbox(Inches(0.8), Inches(1.25), Inches(11.7), Inches(5.4))
    tf21 = box21.text_frame
    tf21.word_wrap = True
    m_pts = [
        ("• Accuracy, Precision, Recall, F1-score, ROC-AUC — ", "lake health classification (target >= 85% accuracy, F1 >= 0.80)."),
        ("• R², RMSE, MAE, MAPE — ", "health score and emission regression (target R² >= 0.85)."),
        ("• Time-split RMSE / directional accuracy — ", "temporal forecasting quality."),
        ("• Cross-lake (held-out lake) validation accuracy — ", "guards against single-lake overfitting."),
        ("• Inference latency (< 1 s per lake scoring) and dashboard page-load time — ", "system efficiency."),
        ("• Carbon-estimate plausibility — ", "CO2-e outputs benchmarked against published lake/reservoir emission ranges."),
        ("• Recommendation relevance — ", "restoration advice reviewed against domain guidelines.")
    ]
    for i, (m_title, m_desc) in enumerate(m_pts):
        p = tf21.paragraphs[0] if i == 0 else tf21.add_paragraph()
        run1 = p.add_run()
        run1.text = m_title
        run1.font.name = FONT_NAME
        run1.font.bold = True
        run1.font.color.rgb = BLACK
        run2 = p.add_run()
        run2.text = m_desc
        run2.font.name = FONT_NAME
        run2.font.color.rgb = BLACK
        p.font.size = Pt(13)
        p.line_spacing = 1.2
        if i > 0:
            p.space_before = Pt(10)

    # 22. SDG Justification
    s22 = prs_full.slides.add_slide(layout)
    add_chrome(s22, "SDG Justification", 22)
    box22 = s22.shapes.add_textbox(Inches(0.8), Inches(1.25), Inches(11.7), Inches(5.4))
    tf22 = box22.text_frame
    tf22.word_wrap = True
    sdg_pts = [
        ("• SDG 6 — Clean Water and Sanitation: ", "Target 6.6 asks to protect and restore water-related ecosystems; the system automates lake-health monitoring and supports restoration decisions."),
        ("• SDG 13 — Climate Action: ", "quantifies the CO2-equivalent reduction achieved by restoration and links it to carbon-credit potential, giving local climate action a measurable, incentivised pathway."),
        ("• SDG 15 — Life on Land: ", "Target 15.1 covers conservation of freshwater-related ecosystems; biodiversity indicators tie improving water quality to ecological recovery."),
        ("• SDG 11 & SDG 17: ", "SDG 11 (sustainable cities: urban lake management) and SDG 17 (partnerships: civic bodies, NGOs and citizens collaborating on restoration).")
    ]
    for i, (s_title, s_desc) in enumerate(sdg_pts):
        p = tf22.paragraphs[0] if i == 0 else tf22.add_paragraph()
        run1 = p.add_run()
        run1.text = s_title
        run1.font.name = FONT_NAME
        run1.font.bold = True
        run1.font.color.rgb = BLACK
        run2 = p.add_run()
        run2.text = s_desc
        run2.font.name = FONT_NAME
        run2.font.color.rgb = BLACK
        p.font.size = Pt(13.5)
        p.line_spacing = 1.25
        if i > 0:
            p.space_before = Pt(14)

    # 23. Expected Outcomes
    s23 = prs_full.slides.add_slide(layout)
    add_chrome(s23, "Expected Outcomes", 23)
    box23 = s23.shapes.add_textbox(Inches(0.8), Inches(1.25), Inches(11.7), Inches(5.4))
    tf23 = box23.text_frame
    tf23.word_wrap = True
    eo_sections = [
        ("Technical results:", [
            "• Lake health score model with >= 85% accuracy and R² >= 0.85; validated before/after CO2-e estimation pipeline.",
            "• Working web dashboard presenting health status, recommendations, carbon impact, credits and biodiversity indicators."
        ]),
        ("Benefits:", [
            "• Days of manual assessment reduced to minutes of automated scoring.",
            "• Restoration decisions backed by data and published evidence; lake conservation made measurable and comparable."
        ]),
        ("Target users:", [
            "• Pollution-control boards and municipal lake authorities; NGOs, CSR and community restoration groups.",
            "• Researchers in limnology and climate science; citizens, volunteers and educational institutions."
        ]),
        ("Practical impact:", [
            "• Data-driven prioritisation of lakes for restoration; transparent public awareness; a replicable template for other Indian cities."
        ])
    ]
    for idx, (sec_title, items) in enumerate(eo_sections):
        p = tf23.paragraphs[0] if idx == 0 else tf23.add_paragraph()
        p.text = sec_title
        p.font.name = FONT_NAME
        p.font.bold = True
        p.font.size = Pt(13)
        p.font.color.rgb = BLACK
        if idx > 0:
            p.space_before = Pt(8)
        for it in items:
            pi = tf23.add_paragraph()
            pi.text = it
            pi.font.name = FONT_NAME
            pi.font.size = Pt(11)
            pi.font.color.rgb = BLACK
            pi.space_before = Pt(2)

    # 24. Gantt Chart
    s24 = prs_full.slides.add_slide(layout)
    add_chrome(s24, "Gantt Chart / Project Schedule", 24)
    t24_shape = s24.shapes.add_table(11, 10, Inches(0.8), Inches(1.3), Inches(11.7), Inches(5.0))
    t24 = t24_shape.table
    t24.columns[0].width = Inches(3.6)
    for c in range(1, 10):
        t24.columns[c].width = Inches(0.9)

    months = ["PHASE", "Aug 26", "Sep 26", "Oct 26", "Nov 26", "Dec 26", "Jan 27", "Feb 27", "Mar 27", "Apr 27"]
    for c, m in enumerate(months):
        cell = t24.cell(0, c)
        cell.fill.solid()
        cell.fill.fore_color.rgb = HEADER_FILL
        p = cell.text_frame.paragraphs[0]
        p.text = m
        p.font.name = FONT_NAME
        p.font.bold = True
        p.font.size = Pt(9.5)
        p.font.color.rgb = BLACK
        p.alignment = PP_ALIGN.CENTER if c > 0 else PP_ALIGN.LEFT

    phases = [
        ("Literature survey & problem definition", [1, 2]),
        ("Requirement analysis & dataset sourcing", [2]),
        ("System design & modular architecture", [2, 3]),
        ("Data collection & preprocessing", [3, 4, 5]),
        ("ML model development & evaluation", [4, 5, 6]),
        ("Restoration recommender module", [5, 6]),
        ("Carbon-impact & credit engine", [6, 7]),
        ("Biodiversity module & dashboard", [7, 8]),
        ("Integration & system testing", [8]),
        ("Documentation & final review", [9])
    ]
    SHADE_FILL = RGBColor(160, 160, 160)
    DARK_FILL = RGBColor(80, 80, 80)
    for r, (p_name, active_cols) in enumerate(phases, start=1):
        cell_name = t24.cell(r, 0)
        cell_name.fill.solid()
        cell_name.fill.fore_color.rgb = WHITE
        p = cell_name.text_frame.paragraphs[0]
        p.text = p_name
        p.font.name = FONT_NAME
        p.font.size = Pt(9)
        p.font.color.rgb = BLACK

        for c in range(1, 10):
            cell = t24.cell(r, c)
            cell.fill.solid()
            if c in active_cols:
                cell.fill.fore_color.rgb = SHADE_FILL if c <= 2 else DARK_FILL
            else:
                cell.fill.fore_color.rgb = WHITE

    f_gantt = s24.shapes.add_textbox(Inches(0.8), Inches(6.4), Inches(11.7), Inches(0.4))
    p = f_gantt.text_frame.paragraphs[0]
    p.text = "Light grey bars: completed · Dark bars: planned · ◆ Review milestones (1st Review: Sep 26, Final Review: Apr 27)"
    p.font.name = FONT_NAME
    p.font.size = Pt(9.5)
    p.font.color.rgb = BLACK

    # 25. Conclusion & Future Scope
    s25 = prs_full.slides.add_slide(layout)
    add_chrome(s25, "Conclusion & Future Scope", 25)
    box25 = s25.shapes.add_textbox(Inches(0.8), Inches(1.25), Inches(11.7), Inches(5.4))
    tf25 = box25.text_frame
    tf25.word_wrap = True
    p_c = tf25.paragraphs[0]
    p_c.text = "Conclusion:"
    p_c.font.name = FONT_NAME
    p_c.font.bold = True
    p_c.font.size = Pt(13)
    p_c.font.color.rgb = BLACK
    c_pts = [
        "• Proposes an AI-based system that assesses lake health, carbon impact and biodiversity in a single platform.",
        "• Combines water-quality parameters, restoration recommendations and greenhouse-gas estimation.",
        "• ML provides lake health scoring and risk detection as decision support.",
        "• Carbon-credit potential gives lake restoration a measurable climate value.",
        "• Aims to support data-driven lake conservation and wider participation in environmental restoration."
    ]
    for cp in c_pts:
        p = tf25.add_paragraph()
        p.text = cp
        p.font.name = FONT_NAME
        p.font.size = Pt(11)
        p.font.color.rgb = BLACK
        p.space_before = Pt(2)

    p_f = tf25.add_paragraph()
    p_f.text = "Future scope:"
    p_f.font.name = FONT_NAME
    p_f.font.bold = True
    p_f.font.size = Pt(13)
    p_f.font.color.rgb = BLACK
    p_f.space_before = Pt(10)
    f_pts = [
        "• Real-time IoT scale-out — dense sensor buoys streaming live data across a city's lake network.",
        "• Satellite integration — Sentinel-2 Chl-a / turbidity retrieval for lakes without in-situ sensors.",
        "• MRV-grade credit pathway — partnering with a carbon standard to pilot a lake-restoration methodology.",
        "• Mobile app with alerts, citizen reporting and gamified contribution tracking.",
        "• Regional generalisation — transfer learning across Indian lake types and climate zones."
    ]
    for fp in f_pts:
        p = tf25.add_paragraph()
        p.text = fp
        p.font.name = FONT_NAME
        p.font.size = Pt(11)
        p.font.color.rgb = BLACK
        p.space_before = Pt(2)

    # 26. References - I
    add_reference_slide(prs_full, "References – I", 26, refs_1_to_10)
    add_reference_slide(prs_full, "References – II", 27, refs_11_to_18)
    add_reference_slide(prs_full, "References – III", 28, refs_19_to_25)

    full_output = r"c:\Users\Victus\Downloads\website\Lake_Ecosystem_Assessment_Full_Project_Presentation.pptx"
    prs_full.save(full_output)
    print(f"Master full presentation saved to: {full_output}")

    # =========================================================================
    # BUILD SURVEY ADD-ON PRESENTATION (10 Slides, Times New Roman, Black Text)
    # =========================================================================
    prs_survey = Presentation()
    prs_survey.slide_width = Inches(13.333)
    prs_survey.slide_height = Inches(7.5)

    # Title slide
    s_s1 = prs_survey.slides.add_slide(layout)
    top_bar = s_s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(0.4), Inches(12.333), Inches(0.06))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = BLACK
    top_bar.line.color.rgb = BLACK

    tb = s_s1.shapes.add_textbox(Inches(0.8), Inches(1.4), Inches(11.7), Inches(2.2))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "Integrated Framework for Lake Ecosystem Assessment\nand Carbon Balance Estimation"
    p.font.name = FONT_NAME
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = BLACK
    p.line_spacing = 1.15

    sub = tf.add_paragraph()
    sub.text = "Comprehensive Literature Survey: 25 Base Papers (10 Original + 15 Extended Papers)"
    sub.font.name = FONT_NAME
    sub.font.size = Pt(14)
    sub.font.color.rgb = BLACK
    sub.space_before = Pt(12)

    gb = s_s1.shapes.add_textbox(Inches(0.8), Inches(4.2), Inches(5.0), Inches(2.0))
    tfg = gb.text_frame
    tfg.paragraphs[0].text = "Project Guide:"
    tfg.paragraphs[0].font.name = FONT_NAME
    tfg.paragraphs[0].font.size = Pt(14)
    tfg.paragraphs[0].font.bold = True
    tfg.paragraphs[0].font.color.rgb = BLACK
    pg2 = tfg.add_paragraph()
    pg2.text = "DIVYA DS\nAssistant Professor, CSE"
    pg2.font.name = FONT_NAME
    pg2.font.size = Pt(12)
    pg2.font.color.rgb = BLACK

    tm = s_s1.shapes.add_textbox(Inches(7.2), Inches(4.2), Inches(5.3), Inches(2.2))
    tft = tm.text_frame
    tft.paragraphs[0].text = "Team Members:"
    tft.paragraphs[0].font.name = FONT_NAME
    tft.paragraphs[0].font.size = Pt(14)
    tft.paragraphs[0].font.bold = True
    tft.paragraphs[0].font.color.rgb = BLACK
    for name, roll in members:
        pm = tft.add_paragraph()
        pm.text = f"{name.ljust(22)} {roll}"
        pm.font.name = FONT_NAME
        pm.font.size = Pt(12)
        pm.font.color.rgb = BLACK

    fl = s_s1.shapes.add_textbox(Inches(0.5), Inches(6.98), Inches(4.0), Inches(0.35))
    fl.text_frame.paragraphs[0].text = "CSE Department"
    fl.text_frame.paragraphs[0].font.name = FONT_NAME
    fl.text_frame.paragraphs[0].font.size = Pt(10)
    fl.text_frame.paragraphs[0].font.color.rgb = BLACK

    # Survey slides
    add_table_slide(prs_survey, "Literature Survey – I", 2, papers_1_to_5)
    add_table_slide(prs_survey, "Literature Survey – II", 3, papers_6_to_10)
    add_table_slide(prs_survey, "Literature Survey – III (Lake Greenhouse Gas & Carbon Flux Estimation)", 4, papers_11_to_15)
    add_table_slide(prs_survey, "Literature Survey – IV (Lake Restoration & Carbon Accounting / MRV)", 5, papers_16_to_20)
    add_table_slide(prs_survey, "Literature Survey – V (Spatio-Temporal Deep Learning, XAI & Biodiversity)", 6, papers_21_to_25)

    # Thematic Mapping
    s_map = prs_survey.slides.add_slide(layout)
    add_chrome(s_map, "Thematic Literature Mapping & Architectural Grounding", 7)
    top_pos = Inches(1.2)
    for title, papers, desc in pillars:
        box = s_map.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.5), top_pos, Inches(12.333), Inches(0.95))
        box.fill.solid()
        box.fill.fore_color.rgb = HEADER_FILL
        box.line.color.rgb = BORDER_COLOR
        box.line.width = Pt(1)
        tf_p = box.text_frame
        tf_p.word_wrap = True
        tf_p.margin_left = Inches(0.18)
        tf_p.margin_top = Inches(0.08)
        tf_p.margin_right = Inches(0.18)
        tf_p.margin_bottom = Inches(0.06)
        p_title = tf_p.paragraphs[0]
        p_title.text = f"{title}   |   Foundational Papers: {papers}"
        p_title.font.name = FONT_NAME
        p_title.font.size = Pt(11)
        p_title.font.bold = True
        p_title.font.color.rgb = BLACK
        p_desc = tf_p.add_paragraph()
        p_desc.text = desc
        p_desc.font.name = FONT_NAME
        p_desc.font.size = Pt(9.5)
        p_desc.font.color.rgb = BLACK
        p_desc.space_before = Pt(3)
        top_pos += Inches(1.08)

    add_reference_slide(prs_survey, "References – I", 8, refs_1_to_10)
    add_reference_slide(prs_survey, "References – II", 9, refs_11_to_18)
    add_reference_slide(prs_survey, "References – III", 10, refs_19_to_25)

    survey_output = r"c:\Users\Victus\Downloads\website\Lake_Ecosystem_Assessment_Literature_Survey_Updated.pptx"
    prs_survey.save(survey_output)
    print(f"Survey add-on presentation saved to: {survey_output}")

if __name__ == "__main__":
    build_presentations()
