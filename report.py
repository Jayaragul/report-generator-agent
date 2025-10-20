import os
import datetime
import uuid
import re
from crewai import Agent, Task, Crew, LLM
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import logging

# Configure logging for traces
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('report_generation.log'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)

# Configure Gemini API (replace with your actual API key)
GEMINI_API_KEY = "api"  # Replace with actual key

class AutoReportGPT:
    def __init__(self, project_title, project_description="", author="Author Name", affiliation="Your Institution"):
        logger.info("=" * 80)
        logger.info("Initializing AutoReportGPT")
        logger.info(f"Project Title: {project_title}")
        logger.info(f"Description: {project_description}")
        logger.info("=" * 80)
        
        self.project_title = project_title
        self.project_description = project_description or f"Exploring {project_title.lower()}."
        self.author = author
        self.affiliation = affiliation
        self.date = datetime.datetime.now().strftime("%B %d, %Y")
        self.sections = {}
        # Use CrewAI's LLM class with Gemini 2.0 Flash
        self.model = LLM(
            model="gemini/gemini-2.0-flash-exp",
            api_key="api"
        )
        logger.info("Model initialized: Gemini 2.0 Flash")

    def generate_latex_preamble(self):
        return r"""
\documentclass[a4paper,12pt]{article}
\usepackage[utf8]{inputenc}
\usepackage[T1]{fontenc}
\usepackage{amsmath}
\usepackage{graphicx}
\usepackage{geometry}
\geometry{margin=1in}
\usepackage{setspace}
\doublespacing
\usepackage{natbib}
\bibliographystyle{apa}
\usepackage{hyperref}
\usepackage{xcolor}
\usepackage{titlesec}
\titleformat{\section}{\large\bfseries}{\thesection}{1em}{}
\begin{document}
"""

    def _clean_text(self, text: str) -> str:
        """Clean LaTeX, Markdown, and formatting remnants for neat professional output."""
        if not text:
            return ""
        s = str(text)
        
        # Remove Python object representations
        s = re.sub(r"\('raw',\s*['\"]?|['\"]?\)$", '', s)
        s = re.sub(r"\('json_dict',\s*None", '', s)
        s = re.sub(r"\('tasks_output',\s*\[", '', s)
        s = re.sub(r"\('token_usage',\s*UsageMetrics\([^)]*\)", '', s)
        s = re.sub(r"TaskOutput\([^)]*\)", '', s)
        s = re.sub(r"description='[^']*',?\s*", '', s)
        s = re.sub(r"expected_output='[^']*',?\s*", '', s)
        s = re.sub(r"summary='[^']*',?\s*", '', s)
        s = re.sub(r"raw=['\"]", '', s)
        
        # Remove code block markers (both ``` and inline `)
        s = re.sub(r"^```(?:latex|text|python|json|bash|shell)?\n?|```$", '', s, flags=re.MULTILINE)
        s = re.sub(r'`([^`]+)`', r'\1', s)  # Inline code markers
        
        # Remove Markdown bold/italic/emphasis markers
        s = re.sub(r'\*\*\*([^*]+)\*\*\*', r'\1', s)  # Bold+italic ***text***
        s = re.sub(r'\*\*([^*]+)\*\*', r'\1', s)  # Bold **text**
        s = re.sub(r'\*([^*\n]+)\*', r'\1', s)  # Italic *text*
        s = re.sub(r'__([^_]+)__', r'\1', s)  # Bold __text__
        s = re.sub(r'_([^_\n]+)_', r'\1', s)  # Italic _text_
        
        # Remove Markdown headers (##, ###, etc.)
        s = re.sub(r'^#{1,6}\s+', '', s, flags=re.MULTILINE)
        
        # Clean Markdown lists - convert to plain bullets
        s = re.sub(r'^\s*[-*+]\s+', '• ', s, flags=re.MULTILINE)  # Unordered lists
        s = re.sub(r'^\s*\d+\.\s+', '• ', s, flags=re.MULTILINE)  # Ordered lists
        
        # Remove Markdown links [text](url)
        s = re.sub(r'\[([^\]]+)\]\([^)]+\)', r'\1', s)
        
        # Remove Markdown images ![alt](url)
        s = re.sub(r'!\[([^\]]*)\]\([^)]+\)', r'\1', s)
        
        # Clean LaTeX sections and environments
        s = re.sub(r'\\section\*?\{([^}]*)\}', r'\1:', s)
        s = re.sub(r'\\subsection\*?\{([^}]*)\}', r'\1:', s)
        s = re.sub(r'\\subsubsection\*?\{([^}]*)\}', r'\1:', s)
        s = re.sub(r'\\begin\{[^}]*\}', '', s)
        s = re.sub(r'\\end\{[^}]*\}', '', s)
        
        # Clean LaTeX formatting commands
        s = re.sub(r'\\textit\{([^}]*)\}', r'\1', s)
        s = re.sub(r'\\emph\{([^}]*)\}', r'\1', s)
        s = re.sub(r'\\textbf\{([^}]*)\}', r'\1', s)
        s = re.sub(r'\\cite\{[^}]*\}', '', s)
        s = re.sub(r'\\label\{[^}]*\}', '', s)
        s = re.sub(r'\\ref\{[^}]*\}', '', s)
        
        # Remove numbered list markers like \1, \2, \3 etc
        s = re.sub(r'\\(\d+)\s*', '', s)
        
        # Remove other LaTeX commands
        s = re.sub(r'\\\w+(?:\[[^\]]*\])?\{[^}]*\}', '', s)
        s = re.sub(r'\\[a-zA-Z]+\*?', '', s)
        
        # Clean remaining special characters
        s = s.replace('{', '').replace('}', '')
        s = s.replace('\\', '')
        
        # Remove standalone asterisks that were part of markdown
        s = re.sub(r'\s+\*\s+', ' ', s)
        s = re.sub(r'^\*\s*', '', s, flags=re.MULTILINE)
        s = re.sub(r'\s+\*$', '', s, flags=re.MULTILINE)
        
        # Remove "Description:" labels (common in references)
        s = re.sub(r'\n\s*Description:\s*', '\n', s, flags=re.IGNORECASE)
        
        # Remove "Content to be added" placeholders
        s = re.sub(r'Content to be added\.?\s*', '', s, flags=re.IGNORECASE)
        
        # Remove excessive punctuation (multiple periods, etc.)
        s = re.sub(r'\.{3,}', '...', s)  # Normalize ellipsis
        
        # Collapse repeated whitespace and fix newlines
        s = re.sub(r'\r\n|\r', '\n', s)
        s = re.sub(r'\n{3,}', '\n\n', s)
        s = re.sub(r'[ \t]+', ' ', s)
        s = re.sub(r'\n\s+', '\n', s)  # Remove leading spaces on new lines
        s = re.sub(r'\s+\n', '\n', s)  # Remove trailing spaces before newlines
        
        # Remove empty lines at start/end
        s = s.strip()
        
        return s

    def _clean_references(self, text: str) -> list:
        """Extract and clean individual references from LaTeX or raw format."""
        if not text:
            return []
        
        cleaned = self._clean_text(text)
        
        # Try to split by common reference patterns
        # Look for author patterns: "Author, A." or "Author et al."
        refs = []
        
        # Split by double newlines or numbered markers
        parts = re.split(r'\n\n+|\n(?=\w+,\s+[A-Z]\.)', cleaned)
        
        for part in parts:
            part = part.strip()
            if not part or len(part) < 20:  # Skip very short fragments
                continue
            
            # Remove "Description:" sections
            if 'Description:' in part:
                part = part.split('Description:')[0].strip()
            
            # Clean up the reference
            part = re.sub(r'\s+', ' ', part)
            part = part.strip('., ')
            
            if part:
                refs.append(part)
        
        return refs

    def define_agents(self):
        # Planning Agent - Decides document structure
        planner_agent = Agent(
            role="Research Planning Agent",
            goal="Create a comprehensive professional report structure with all necessary sections and subsections.",
            backstory="Expert in academic research paper structure and ML project documentation. Ensures all critical sections are included.",
            llm=self.model
        )
        
        # Agent for Title Page and Keywords
        title_agent = Agent(
            role="Title and Keywords Generator",
            goal="Create a professional title page and relevant keywords.",
            backstory="Expert in academic formatting and keyword selection.",
            llm=self.model
        )

        # Agent for Abstract
        abstract_agent = Agent(
            role="Abstract Writer",
            goal="Write a concise abstract summarizing the research.",
            backstory="Skilled in summarizing complex research in 150–300 words.",
            llm=self.model
        )

        # Agent for Introduction
        intro_agent = Agent(
            role="Introduction Writer",
            goal="Craft an introduction with background, literature review, research gap, and objectives.",
            backstory="Experienced in academic writing with a focus on contextualizing research.",
            llm=self.model
        )

        # Agent for Literature Review
        lit_review_agent = Agent(
            role="Literature Review Specialist",
            goal="Synthesize prior research and identify gaps.",
            backstory="Expert in reviewing and critiquing academic literature.",
            llm=self.model
        )

        # Agent for Data Acquisition
        data_acquisition_agent = Agent(
            role="Data Acquisition Specialist",
            goal="Detail data sources, collection methods, and dataset characteristics.",
            backstory="Expert in remote sensing data, satellite imagery, and geospatial datasets. Specialized in documenting data collection for ML projects.",
            llm=self.model
        )

        # Agent for Data Preprocessing
        data_preprocessing_agent = Agent(
            role="Data Preprocessing Engineer",
            goal="Describe data cleaning, transformation, feature engineering, and preprocessing pipelines.",
            backstory="Specialist in data preparation for machine learning, with expertise in image processing and feature extraction.",
            llm=self.model
        )

        # Agent for Model Training
        model_training_agent = Agent(
            role="Model Training Specialist",
            goal="Detail model architecture, training process, hyperparameters, and optimization strategies.",
            backstory="Expert in deep learning model training, specializing in CNNs and neural network optimization.",
            llm=self.model
        )

        # Agent for Model Evaluation
        model_evaluation_agent = Agent(
            role="Model Evaluation Analyst",
            goal="Present evaluation metrics, comparison with baselines, and performance analysis.",
            backstory="Specialist in ML model evaluation, statistical analysis, and performance metrics interpretation.",
            llm=self.model
        )

        # Agent for System Architecture
        architecture_agent = Agent(
            role="System Architecture Designer",
            goal="Describe the overall system architecture, components, and deployment pipeline.",
            backstory="Expert in ML system design, software architecture, and deployment strategies.",
            llm=self.model
        )

        # Agent for Methodology (general)
        methodology_agent = Agent(
            role="Methodology Designer",
            goal="Detail the overall research design and methodology framework.",
            backstory="Specialist in research methodology and technical writing.",
            llm=self.model
        )

        # Agent for Results
        results_agent = Agent(
            role="Results Presenter",
            goal="Present findings clearly with textual descriptions of results.",
            backstory="Skilled in data presentation and academic reporting.",
            llm=self.model
        )

        # Agent for System Deployment
        deployment_agent = Agent(
            role="System Deployment Engineer",
            goal="Describe deployment strategy, scalability, and production implementation.",
            backstory="Expert in ML model deployment, cloud infrastructure, and production systems.",
            llm=self.model
        )

        # Agent for Discussion
        discussion_agent = Agent(
            role="Discussion Analyst",
            goal="Interpret results, compare with prior work, and discuss implications.",
            backstory="Expert in critical analysis and academic discourse.",
            llm=self.model
        )

        # Agent for Conclusion
        conclusion_agent = Agent(
            role="Conclusion Writer",
            goal="Summarize findings and suggest future work.",
            backstory="Proficient in synthesizing research outcomes.",
            llm=self.model
        )

        # Agent for Acknowledgments
        acknowledgments_agent = Agent(
            role="Acknowledgments Writer",
            goal="Write professional acknowledgments section.",
            backstory="Expert in academic acknowledgment protocols and professional tone.",
            llm=self.model
        )

        # Agent for References
        references_agent = Agent(
            role="References Compiler",
            goal="Compile APA-style references relevant to the project.",
            backstory="Expert in citation management and APA style.",
            llm=self.model
        )

        # Formatter Agent - Polishes everything
        formatter_agent = Agent(
            role="Formatting and Polish Agent",
            goal="Polish all sections for consistency, grammar, flow, and professional academic tone.",
            backstory="Expert in academic writing standards, grammar, and document formatting. Ensures Times New Roman style and justified alignment.",
            llm=self.model
        )

        # Summarizer Agent - Creates executive summary
        summarizer_agent = Agent(
            role="Executive Summary Agent",
            goal="Create a compelling executive summary and refined abstract from all sections.",
            backstory="Specialist in distilling complex research into concise, impactful summaries.",
            llm=self.model
        )

        return {
            "planner": planner_agent,
            "title": title_agent,
            "abstract": abstract_agent,
            "intro": intro_agent,
            "lit_review": lit_review_agent,
            "data_acquisition": data_acquisition_agent,
            "data_preprocessing": data_preprocessing_agent,
            "model_training": model_training_agent,
            "model_evaluation": model_evaluation_agent,
            "architecture": architecture_agent,
            "methodology": methodology_agent,
            "results": results_agent,
            "deployment": deployment_agent,
            "discussion": discussion_agent,
            "conclusion": conclusion_agent,
            "acknowledgments": acknowledgments_agent,
            "references": references_agent,
            "formatter": formatter_agent,
            "summarizer": summarizer_agent
        }

    def define_tasks(self, agents):
        # STAGE 1: Planning Task
        planning_task = Task(
            description=f"""You are a research planning agent. Given the topic: {self.project_title}, create a professional ML research report structure.
            
            Identify all major sections needed for: {self.project_description}
            
            Required sections:
            - Abstract
            - Introduction (with background and literature gaps)
            - Literature Review
            - Data Acquisition (data sources, satellite imagery, datasets)
            - Data Preprocessing (cleaning, feature engineering, transformations)
            - Model Training (architecture, hyperparameters, training process)
            - Model Evaluation (metrics, baseline comparison, performance analysis)
            - System Architecture (overall design and components)
            - System Deployment (production implementation and scalability)
            - Results (key findings and outputs)
            - Discussion (interpretation and implications)
            - Conclusion (summary and future work)
            - Acknowledgments
            - References
            
            Confirm this structure is comprehensive and suitable for an academic ML project report.""",
            agent=agents["planner"],
            expected_output="Confirmation of report structure with all necessary sections identified."
        )

        # STAGE 2: Parallel Content Generation Tasks
        title_task = Task(
            description=f"""Generate a professional title page for: {self.project_title}
            
            Include:
            - Main title: {self.project_title}
            - Author: {self.author}
            - Affiliation: {self.affiliation}
            - Date: {self.date}
            - 5-7 relevant keywords: machine learning, solar energy, geospatial analysis, deep learning, renewable energy, rooftop detection, GIS
            
            Format professionally for an academic report.""",
            agent=agents["title"],
            expected_output="Title page content with keywords in professional format.",
            context=[planning_task]
        )

        abstract_task = Task(
            description=f"""Write a concise abstract (150-300 words) for: {self.project_title}
            
            Project description: {self.project_description}
            
            Include:
            - Research context and motivation
            - Objectives of the study
            - Methodology overview (ML techniques used)
            - Key findings and results
            - Significance and potential impact
            
            Use professional academic tone. This will be refined later by the summarizer agent.""",
            agent=agents["abstract"],
            expected_output="Well-structured abstract within word limit.",
            context=[planning_task]
        )

        intro_task = Task(
            description=f"""Write the Introduction section for: {self.project_title}
            
            Project description: {self.project_description}
            
            Include:
            - Background on renewable energy crisis and solar power potential
            - Challenges in assessing rooftop solar capacity at scale
            - Importance of accurate solar potential mapping for urban planning
            - Role of machine learning in automating geospatial analysis
            - Research gap this project addresses (scalability, automation, accuracy)
            - Clear research objectives: develop ML model for solar potential mapping
            - Expected contributions to the field
            
            Target length: ~450-550 words. Professional academic tone with proper flow.""",
            agent=agents["intro"],
            expected_output="Comprehensive introduction with clear objectives.",
            context=[planning_task]
        )

        lit_review_task = Task(
            description=f"""Write the Literature Review section for: {self.project_title}
            
            Project description: {self.project_description}
            
            Cover these areas with proper citations:
            - Traditional solar potential assessment methods (GIS-based, manual surveys)
            - Machine learning applications in renewable energy forecasting and mapping
            - Deep learning for satellite imagery analysis (CNNs, ResNets, U-Net)
            - Remote sensing techniques for building detection and roof characterization
            - Geospatial data integration and processing pipelines
            - Recent advances in automated solar potential estimation (2018-2024)
            - Gaps: scalability limitations, data quality issues, model generalization
            
            Include 10-15 relevant citations in proper format.
            Target length: ~650-750 words.""",
            agent=agents["lit_review"],
            expected_output="Comprehensive literature review with proper citations.",
            context=[planning_task]
        )

        data_acquisition_task = Task(
            description=f"""Write the Data Acquisition section for: {self.project_title}
            
            Project description: {self.project_description}
            
            Detail these aspects:
            - Primary data source: High-resolution satellite imagery (Google Earth, Sentinel-2, or Planet Labs)
            - Spatial resolution: 0.5-1 meter per pixel
            - Geographic coverage: Urban/suburban areas in [specify region]
            - Temporal data: Imagery from 2020-2024
            - Building footprint data: OpenStreetMap or municipal GIS databases
            - Weather data: Solar irradiance, cloud cover from NASA or NREL databases
            - Roof characteristics: Slope, orientation, shading information
            - Data formats: GeoTIFF, Shapefiles, HDF5
            - Dataset size and storage requirements
            - Licensing and data access procedures
            
            Be specific and technical. Target length: ~450-550 words.""",
            agent=agents["data_acquisition"],
            expected_output="Detailed data acquisition methodology with specific sources.",
            context=[planning_task]
        )

        data_preprocessing_task = Task(
            description=f"""Write the Data Preprocessing section for: {self.project_title}
            
            Project description: {self.project_description}
            
            Describe comprehensive preprocessing pipeline:
            - Image preprocessing: Resizing to 256x256 or 512x512, normalization to [0,1]
            - Color space conversion if needed (RGB to HSV for shadow detection)
            - Data augmentation: Rotation, flipping, brightness adjustment, random crops
            - Feature extraction: Edge detection, texture analysis, NDVI calculation
            - Handling cloudy or corrupted imagery (quality filtering)
            - Roof segmentation and masking techniques
            - Label creation: Ground truth solar potential values (kWh/year)
            - Data splitting: 70% training, 15% validation, 15% testing
            - Stratified sampling to ensure geographic diversity
            - Batch creation and data loading pipeline (PyTorch/TensorFlow DataLoaders)
            - Tools and libraries: Python, OpenCV, GDAL, NumPy, Pandas
            
            Include code frameworks mentioned. Target length: ~550-650 words.""",
            agent=agents["data_preprocessing"],
            expected_output="Comprehensive preprocessing methodology with technical specifics.",
            context=[planning_task]
        )

        model_training_task = Task(
            description=f"""Write the Model Training section for: {self.project_title}
            
            Project description: {self.project_description}
            
            Provide detailed training methodology:
            - Model architecture: ResNet-50 or U-Net based CNN for regression
            - Network structure: Convolutional layers, pooling, fully connected layers
            - Input layer: 256x256x3 (RGB images)
            - Output: Solar potential value (continuous regression) or classification (high/medium/low)
            - Hyperparameters: Learning rate 0.001, batch size 32, epochs 100
            - Optimizer: Adam with weight decay 1e-5
            - Loss function: Mean Squared Error (MSE) for regression or Cross-Entropy for classification
            - Learning rate scheduler: ReduceLROnPlateau with patience 10
            - Regularization: Dropout (0.5), L2 regularization, batch normalization
            - Training strategy: Transfer learning from ImageNet pretrained weights
            - Hardware: NVIDIA RTX 3090 or Tesla V100 GPU
            - Training time: ~8-12 hours for 100 epochs
            - Checkpointing and early stopping (patience 15 epochs)
            - Challenges: Overfitting mitigation, class imbalance handling
            
            Be technically precise. Target length: ~550-650 words.""",
            agent=agents["model_training"],
            expected_output="Detailed model training methodology with architecture details.",
            context=[planning_task]
        )

        model_evaluation_task = Task(
            description=f"""Write the Model Evaluation section for: {self.project_title}
            
            Project description: {self.project_description}
            
            Present comprehensive evaluation:
            - Metrics used: RMSE, MAE, R² score for regression; Accuracy, Precision, Recall, F1-score for classification
            - Training performance: Final training loss, convergence behavior
            - Validation performance: Best validation metrics, overfitting analysis
            - Test set performance: Generalization to unseen data
            - Baseline comparison: Traditional GIS methods vs. ML model (show improvement)
            - Cross-validation results: 5-fold CV with mean and standard deviation
            - Error analysis: Where model performs well vs. poorly (urban vs. rural, different roof types)
            - Confusion matrix interpretation (if classification task)
            - Statistical significance testing (t-test or ANOVA)
            - Model limitations: Edge cases, failure modes, uncertainty quantification
            - Comparison with state-of-the-art methods from literature
            
            Include quantitative results. Target length: ~550-650 words.""",
            agent=agents["model_evaluation"],
            expected_output="Comprehensive model evaluation with metrics and comparisons.",
            context=[planning_task]
        )

        architecture_task = Task(
            description=f"""Write the System Architecture section for: {self.project_title}
            
            Project description: {self.project_description}
            
            Describe system design:
            - Overall architecture: Multi-tier system (data layer, processing layer, presentation layer)
            - Data ingestion pipeline: Automated satellite image download and preprocessing
            - Model inference module: Batch processing or real-time prediction API
            - Database architecture: PostgreSQL with PostGIS extension for geospatial data
            - Results storage: Solar potential maps stored as raster and vector layers
            - GIS integration: QGIS or ArcGIS compatibility for visualization
            - Web interface: Interactive map dashboard (Leaflet or Mapbox)
            - API design: RESTful endpoints for querying solar potential by location
            - Component interaction diagram: Data flow from input to output
            
            Target length: ~450-550 words.""",
            agent=agents["architecture"],
            expected_output="Clear system architecture description with component details.",
            context=[planning_task]
        )

        deployment_task = Task(
            description=f"""Write the System Deployment section for: {self.project_title}
            
            Project description: {self.project_description}
            
            Detail deployment strategy:
            - Deployment platform: AWS EC2 or Google Cloud Platform with GPU instances
            - Containerization: Docker containers for reproducibility
            - Model serving: Flask or FastAPI REST API with TensorFlow Serving
            - Scalability: Load balancing, horizontal scaling for high traffic
            - Performance optimization: Model quantization, TensorRT for faster inference
            - Caching strategy: Redis for frequently queried regions
            - Monitoring: Prometheus and Grafana for system metrics, model performance tracking
            - Logging: Centralized logging with ELK stack (Elasticsearch, Logstash, Kibana)
            - Maintenance: Automated retraining pipeline with new data
            - User interface: Web-based dashboard for stakeholders (energy planners, homeowners)
            - Accessibility: Mobile-responsive design, WCAG compliance
            - Security: API authentication, data encryption, privacy considerations
            
            Target length: ~450-550 words.""",
            agent=agents["deployment"],
            expected_output="Comprehensive deployment strategy with implementation details.",
            context=[planning_task]
        )

        results_task = Task(
            description=f"""Write the Results section for: {self.project_title}
            
            Project description: {self.project_description}
            
            Present key findings:
            - Model performance metrics: RMSE of X kWh/year, R² score of 0.XX
            - Classification accuracy: XX% overall accuracy (if applicable)
            - Solar potential maps generated for X sq km area covering Y buildings
            - Geographic distribution of results: High potential areas identified (south-facing roofs, low shading)
            - Comparison with ground truth: Validation against actual solar installations shows XX% agreement
            - Performance across different building types: Residential, commercial, industrial
            - Seasonal variation analysis if applicable
            - Computational efficiency: Inference time X seconds per building
            - Total estimated solar potential: XX GWh/year for study region
            - Practical insights: Percentage of rooftops suitable for solar installation (>80% coverage)
            - Validation case studies: Specific neighborhoods or buildings analyzed in detail
            
            Focus on textual descriptions with clear quantitative results. Target length: ~450-550 words.""",
            agent=agents["results"],
            expected_output="Clear presentation of results and findings.",
            context=[planning_task]
        )

        discussion_task = Task(
            description=f"""Write the Discussion section for: {self.project_title}
            
            Project description: {self.project_description}
            
            Analyze and interpret:
            - How results address research objectives: Successfully automated solar potential mapping at scale
            - Comparison with previous studies: Improved accuracy over traditional GIS methods (cite specific papers)
            - Interpretation of performance: Why model works well for certain roof types and struggles with others
            - Research gap addressed: Demonstrated scalability and automation advantages
            - Strengths of approach: High accuracy, efficiency, scalability to large regions
            - Limitations: Dependency on high-quality satellite imagery, difficulty with complex roof geometries
            - Unexpected findings: Certain urban areas have higher potential than expected
            - Practical implications: Can inform solar policy, urban planning, installation prioritization
            - Cost-benefit considerations: Reduced survey costs vs. improved targeting
            - Contribution to field: Advances automated renewable energy assessment
            - Future research directions: Integration with economic modeling, real-time updates, 3D modeling
            
            Target length: ~550-650 words.""",
            agent=agents["discussion"],
            expected_output="Thoughtful discussion interpreting results and implications.",
            context=[planning_task]
        )

        conclusion_task = Task(
            description=f"""Write the Conclusion section for: {self.project_title}
            
            Project description: {self.project_description}
            
            Summarize the research:
            - Recap research problem: Need for scalable solar potential assessment
            - Summary of approach: ML-based automated mapping using satellite imagery
            - Key findings: Achieved XX% accuracy, mapped YY buildings, identified ZZ GWh potential
            - Achievement of objectives: Successfully developed and validated ML model
            - Main contributions: Scalable methodology, open-source tools, policy insights
            - Practical impact: Enables data-driven solar energy planning and investment decisions
            - Limitations acknowledged: Data requirements, computational costs, generalization challenges
            - Future work: Extend to more regions, integrate economic analysis, improve model robustness
            - Broader significance: Supports renewable energy transition and climate goals
            
            Concise and impactful. Target length: ~350-450 words.""",
            agent=agents["conclusion"],
            expected_output="Concise conclusion summarizing the research.",
            context=[planning_task]
        )

        acknowledgments_task = Task(
            description=f"""Write the Acknowledgments section for: {self.project_title}
            
            Include professional acknowledgments:
            - Academic advisors and mentors (Dr. [Name], thesis supervisor)
            - Data providers: Google Earth, NASA, NREL, OpenStreetMap contributors
            - Computational resources: [University/Company] HPC cluster or cloud credits
            - Funding sources: Self-funded OR [Grant name if applicable]
            - Open-source community: TensorFlow, PyTorch, GDAL developers
            - Peer reviewers and colleagues who provided feedback
            - Family and friends for support during research
            
            Keep professional and sincere tone. Target length: ~100-150 words.""",
            agent=agents["acknowledgments"],
            expected_output="Professional acknowledgments section.",
            context=[planning_task]
        )

        references_task = Task(
            description=f"""Compile a comprehensive References section in APA style for: {self.project_title}
            
            Project description: {self.project_description}
            
            Include 18-25 relevant references covering:
            1. Solar energy potential assessment methodologies (3-5 papers)
            2. Machine learning for renewable energy applications (3-4 papers)
            3. Deep learning architectures (ResNet, U-Net, CNNs) (3-4 papers)
            4. Remote sensing and satellite imagery analysis (3-4 papers)
            5. GIS and geospatial analysis techniques (2-3 papers)
            6. Recent solar mapping studies using ML (2018-2024) (3-5 papers)
            7. Key frameworks: TensorFlow, PyTorch documentation (1-2 refs)
            
            Format each reference in APA 7th edition:
            Author(s). (Year). Title. Journal/Conference, Volume(Issue), Pages. DOI or URL
            
            Use realistic academic sources.""",
            agent=agents["references"],
            expected_output="Properly formatted APA-style references (18-25 entries).",
            context=[planning_task]
        )

        # STAGE 3: Formatting Task
        formatting_task = Task(
            description=f"""Polish the entire report for: {self.project_title}
            
            Your tasks as Formatting Agent:
            - Ensure consistent professional academic tone throughout all sections
            - Fix grammar, punctuation, and sentence structure errors
            - Improve transitions between sections for logical flow
            - Eliminate redundancy, wordiness, and verbose language
            - Ensure technical terminology is used correctly and consistently
            - Verify logical flow: Introduction → Methods → Results → Discussion → Conclusion
            - Check that all sections maintain formal academic writing standards
            - Ensure paragraphs have clear topic sentences and coherent structure
            - Standardize formatting: consistent heading styles, proper citations
            - Remove any informal language or colloquialisms
            - Ensure Times New Roman style guide compliance
            - Verify justified alignment readiness for all paragraphs
            
            CRITICAL: Do not change technical content, results, or methodology details. Only improve clarity, flow, and professional presentation.
            
            Return the complete polished report with all sections improved.""",
            agent=agents["formatter"],
            expected_output="Polished, consistent report with professional academic tone and improved flow.",
            context=[title_task, abstract_task, intro_task, lit_review_task, data_acquisition_task, 
                    data_preprocessing_task, model_training_task, model_evaluation_task, 
                    architecture_task, deployment_task, results_task, discussion_task, 
                    conclusion_task, acknowledgments_task, references_task]
        )

        # STAGE 4: Summarizing Task
        summarizing_task = Task(
            description=f"""Create an enhanced Executive Summary and refined Abstract for: {self.project_title}
            
            Using ALL completed and formatted sections, create:
            
            1. REFINED ABSTRACT (200-250 words):
               - Capture the essence of the entire research
               - Include: Context, Problem, Methodology, Key Results, Significance
               - Make it compelling and suitable for standalone reading
               - Ensure it accurately reflects the detailed content in all sections
            
            2. EXECUTIVE SUMMARY (300-400 words):
               - High-level overview for non-technical stakeholders
               - Emphasize practical implications and business value
               - Include: Problem statement, Solution approach, Key findings, Impact, Recommendations
               - Highlight quantitative results (accuracy, coverage, potential energy generated)
               - Explain significance for policy makers and energy planners
            
            Both should be:
            - Concise yet comprehensive
            - Accessible to both technical and non-technical audiences
            - Compelling and highlight research significance
            - Free of jargon where possible, with explanations where necessary
            
            This is the final polish - make it publication-ready.""",
            agent=agents["summarizer"],
            expected_output="Executive summary (300-400 words) and refined abstract (200-250 words).",
            context=[title_task, abstract_task, intro_task, lit_review_task, data_acquisition_task, 
                    data_preprocessing_task, model_training_task, model_evaluation_task, 
                    architecture_task, deployment_task, results_task, discussion_task, 
                    conclusion_task, acknowledgments_task, references_task, formatting_task]
        )

        tasks = [
            planning_task,
            title_task,
            abstract_task,
            intro_task,
            lit_review_task,
            data_acquisition_task,
            data_preprocessing_task,
            model_training_task,
            model_evaluation_task,
            architecture_task,
            deployment_task,
            results_task,
            discussion_task,
            conclusion_task,
            acknowledgments_task,
            references_task,
            formatting_task,
            summarizing_task
        ]
        return tasks

    def generate_report(self):
        logger.info("\n" + "=" * 80)
        logger.info("MULTI-STAGE REPORT GENERATION PROCESS")
        logger.info("=" * 80)

        logger.info("Step 1: Defining agents (Planning + Subagents + Formatter + Summarizer)...")
        agents = self.define_agents()
        logger.info(f"[OK] Created {len(agents)} specialized agents")

        logger.info("Step 2: Defining tasks (4 stages: Planning → Content → Formatting → Summarizing)...")
        tasks = self.define_tasks(agents)
        logger.info(f"[OK] Created {len(tasks)} tasks across multiple stages")

        logger.info("Step 3: Creating crew with parallel execution capability...")
        # CrewAI will automatically parallelize independent tasks
        crew = Crew(
            agents=list(agents.values()), 
            tasks=tasks, 
            verbose=True,
            process='sequential'  # Sequential to respect context dependencies between stages
        )

        logger.info("Step 4: Running crew kickoff...")
        logger.info("  -> Stage 1: Planning agent confirms structure")
        logger.info("  -> Stage 2: Subagents generate specialized content (parallel where possible)")
        logger.info("  -> Stage 3: Formatter polishes all sections")
        logger.info("  -> Stage 4: Summarizer creates executive summary")
        logger.info("(This may take 15-30 minutes depending on API speed)...")
        
        results = crew.kickoff()
        logger.info("[OK] Crew execution completed - all stages finished")

        # Store results with better section mapping
        logger.info("Step 5: Processing and mapping results to sections...")
        
        # Define section mapping from agent roles to our expected section keys
        section_mapping = {
            "research_planning_agent": "planning",
            "title_and_keywords_generator": "title",
            "abstract_writer": "abstract",
            "introduction_writer": "introduction",
            "literature_review_specialist": "literature_review",
            "data_acquisition_specialist": "data_acquisition",
            "data_preprocessing_engineer": "data_preprocessing",
            "model_training_specialist": "model_training",
            "model_evaluation_analyst": "model_evaluation",
            "system_architecture_designer": "architecture",
            "methodology_designer": "methodology",
            "results_presenter": "results",
            "system_deployment_engineer": "deployment",
            "discussion_analyst": "discussion",
            "conclusion_writer": "conclusion",
            "acknowledgments_writer": "acknowledgments",
            "references_compiler": "references",
            "formatting_and_polish_agent": "formatted_report",
            "executive_summary_agent": "executive_summary"
        }
        
        # Access tasks_output if available (CrewAI returns TaskOutput objects)
        if hasattr(results, 'tasks_output') and results.tasks_output:
            task_outputs = results.tasks_output
            logger.info(f"Found {len(task_outputs)} task outputs")
            
            for i, task_output in enumerate(task_outputs):
                if hasattr(task_output, 'agent') and hasattr(task_output.agent, 'role'):
                    agent_role = task_output.agent.role.lower().replace(" ", "_")
                elif i < len(tasks):
                    agent_role = tasks[i].agent.role.lower().replace(" ", "_")
                else:
                    agent_role = f"unknown_{i}"
                
                section_key = section_mapping.get(agent_role, agent_role)
                
                # Extract actual text from task output
                if hasattr(task_output, 'raw'):
                    result_text = str(task_output.raw)
                elif hasattr(task_output, 'output'):
                    result_text = str(task_output.output)
                elif hasattr(task_output, 'result'):
                    result_text = str(task_output.result)
                else:
                    result_text = str(task_output)
                
                self.sections[section_key] = result_text
                logger.info(f"  [OK] Processed {i+1}/{len(task_outputs)}: {section_key} ({len(result_text)} chars)")
        else:
            # Fallback: try to iterate through results as list
            logger.info("Using fallback result processing...")
            result_list = results if isinstance(results, list) else [results]
            
            for i, result in enumerate(result_list):
                if i < len(tasks):
                    agent_key = tasks[i].agent.role.lower().replace(" ", "_")
                    section_key = section_mapping.get(agent_key, agent_key)
                    
                    # Extract actual text from result object
                    if hasattr(result, 'raw'):
                        result_text = str(result.raw)
                    elif hasattr(result, 'output'):
                        result_text = str(result.output)
                    else:
                        result_text = str(result)
                    
                    self.sections[section_key] = result_text
                    logger.info(f"  [OK] Processed {i+1}/{len(result_list)}: {section_key} ({len(result_text)} chars)")

        logger.info("=" * 80)
        logger.info("MULTI-STAGE REPORT GENERATION COMPLETE!")
        logger.info("=" * 80 + "\n")
        
        # Debug: Print all stored section keys
        logger.info("DEBUG: Stored section keys:")
        for key in self.sections.keys():
            content_len = len(str(self.sections[key]))
            logger.info(f"  - {key}: {content_len} chars")

    def save_report(self, filename="report.tex"):
        with open(filename, "w", encoding="utf-8") as f:
            f.write(self.generate_latex_preamble())
            for section in [
                "title_and_keywords_generator", "abstract_writer", "introduction_writer",
                "literature_review_specialist", "methodology_designer", "results_presenter",
                "discussion_analyst", "conclusion_writer", "references_compiler"
            ]:
                content = self.sections.get(section, "")
                f.write(str(content) + "\n\n")
            f.write(r"\end{document}")

    def save_report_docx(self, filename="report.docx", max_pages=15):
        """Save the report in Word document format ready for submission.

        Enforces:
        - Times New Roman for all text (global style)
        - A clear index (table of contents-style list) with the user's requested sections
        - Numbered section headings with consistent spacing
        - Justified alignment for all paragraphs
        - Clean, numbered References when LaTeX \bibitem entries are present
        - Page limit enforcement (default 15 pages)
        """
        logger.info(f"Saving report to Word document: {filename}")
        logger.info(f"Target page limit: {max_pages} pages")

        doc = Document()

        # Set global default style to Times New Roman
        style = doc.styles['Normal']
        style.font.name = 'Times New Roman'
        style.font.size = Pt(12)
        style.paragraph_format.line_spacing = 1.5
        style.paragraph_format.space_before = Pt(0)
        style.paragraph_format.space_after = Pt(6)
        style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

        # Set document margins
        for sec in doc.sections:
            sec.top_margin = Inches(1)
            sec.bottom_margin = Inches(1)
            sec.left_margin = Inches(1)
            sec.right_margin = Inches(1)

        # Title page
        title = doc.add_paragraph()
        title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        title.paragraph_format.space_before = Pt(72)  # 1 inch from top
        run = title.add_run(self.project_title + '\n')
        run.font.name = 'Times New Roman'
        run.font.size = Pt(18)
        run.font.bold = True

        run2 = title.add_run(f"\n{self.author}\n{self.affiliation}\n{self.date}\n")
        run2.font.name = 'Times New Roman'
        run2.font.size = Pt(12)

        doc.add_page_break()

        # Sections order required by the user (index + topics)
        ordered_sections = [
            'Executive Summary',  # NEW - High-level overview
            'Abstract',
            'Introduction',
            'Literature Review',
            'Data Acquisition',  # NEW
            'Data Preprocessing',  # NEW
            'Model Training',  # NEW
            'Model Evaluation',  # NEW
            'Architecture',  # NEW
            'System Deployment',  # NEW
            'Results',
            'Discussion',
            'Conclusion',
            'Acknowledgments',  # NEW
            'References'
        ]

        # Index / Table of Contents (simple list of sections)
        toc_heading = doc.add_heading('Index', level=1)
        for run in toc_heading.runs:
            run.font.name = 'Times New Roman'
            run.font.size = Pt(14)
            run.font.bold = True
        toc_heading.paragraph_format.space_before = Pt(0)
        toc_heading.paragraph_format.space_after = Pt(12)
        
        for i, sec_title in enumerate(ordered_sections, start=1):
            p = doc.add_paragraph(f"{i}. {sec_title}")
            for run in p.runs:
                run.font.name = 'Times New Roman'
                run.font.size = Pt(12)
            p.paragraph_format.line_spacing = 1.5
            p.paragraph_format.space_after = Pt(3)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT  # Index items left-aligned
        
        doc.add_page_break()

        # Map our internal section keys to the user's section titles
        key_map = {
            'planning': None,  # Not displayed in final report
            'title': 'Title',  # Already handled in title page
            'abstract': 'Abstract',
            'executive_summary': 'Executive Summary',  # NEW
            'introduction': 'Introduction',
            'literature_review': 'Literature Review',
            'data_acquisition': 'Data Acquisition',  # NEW
            'data_preprocessing': 'Data Preprocessing',  # NEW
            'model_training': 'Model Training',  # NEW
            'model_evaluation': 'Model Evaluation',  # NEW
            'architecture': 'Architecture',  # NEW
            'methodology': 'Methodology',  # Fallback if used
            'deployment': 'System Deployment',  # NEW
            'results': 'Results',
            'discussion': 'Discussion',
            'conclusion': 'Conclusion',
            'acknowledgments': 'Acknowledgments',  # NEW
            'references': 'References',
            'formatted_report': None  # Used for polishing, not separate section
        }

        # Helper to find content for a given user section title
        def find_content_for(title_name):
            # prefer exact mappings
            for k, v in key_map.items():
                if v and v.lower() == title_name.lower():
                    content = self.sections.get(k, '')
                    if content:
                        return content
            # fallback: search by keyword
            for k, v in self.sections.items():
                if title_name.lower().replace(' ', '_') in k.lower():
                    return v
            return ''

        # Helper to truncate content to approximate word limit
        def truncate_to_words(text, max_words):
            if not text:
                return text
            words = text.split()
            if len(words) <= max_words:
                return text
            return ' '.join(words[:max_words]) + '...'

        # Calculate approximate words per section based on page limit
        # Approx: 500 words per page, reserve 2 pages for title + index
        total_words_budget = (max_pages - 2) * 500
        words_per_section = total_words_budget // len(ordered_sections)
        logger.info(f"Word budget per section: ~{words_per_section} words")

        # Add each ordered section with numbering and Times New Roman
        for idx, sec_title in enumerate(ordered_sections, start=1):
            content_raw = find_content_for(sec_title)
            content = self._clean_text(content_raw)
            
            # Truncate content to fit page budget
            content = truncate_to_words(content, words_per_section)

            # Add numbered heading with proper spacing
            heading_para = doc.add_paragraph()
            heading_run = heading_para.add_run(f"{idx}. {sec_title}")
            heading_run.font.name = 'Times New Roman'
            heading_run.font.size = Pt(14)
            heading_run.font.bold = True
            heading_para.paragraph_format.space_before = Pt(12)
            heading_para.paragraph_format.space_after = Pt(6)
            heading_para.paragraph_format.line_spacing = 1.0
            heading_para.alignment = WD_ALIGN_PARAGRAPH.LEFT

            # Special handling for References
            if sec_title == 'References' and content_raw:
                logger.info("  Processing references section with enhanced cleaning")
                # Try bibitem parsing first
                bib_items = re.findall(r'\\bibitem\{([^}]*)\}([\s\S]*?)(?=\\bibitem\{|$)', content_raw)
                
                if bib_items:
                    logger.info(f"  Found {len(bib_items)} bibitem entries")
                    for n, (key, bibtext) in enumerate(bib_items, start=1):
                        entry = self._clean_text(bibtext)
                        # Truncate individual reference if too long
                        entry = truncate_to_words(entry, 50)
                        if entry:
                            para = doc.add_paragraph(style='List Number')
                            run = para.add_run(entry)
                            run.font.name = 'Times New Roman'
                            run.font.size = Pt(12)
                            para.paragraph_format.line_spacing = 1.5
                            para.paragraph_format.space_before = Pt(0)
                            para.paragraph_format.space_after = Pt(6)
                            para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                else:
                    # Use smart reference extraction
                    refs = self._clean_references(content_raw)
                    logger.info(f"  Extracted {len(refs)} references using smart parsing")
                    for n, ref in enumerate(refs, start=1):
                        ref = truncate_to_words(ref, 50)
                        if ref:
                            para = doc.add_paragraph(style='List Number')
                            run = para.add_run(ref)
                            run.font.name = 'Times New Roman'
                            run.font.size = Pt(12)
                            para.paragraph_format.line_spacing = 1.5
                            para.paragraph_format.space_before = Pt(0)
                            para.paragraph_format.space_after = Pt(6)
                            para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                continue

            # Regular section content
            if content:
                paragraphs = [p.strip() for p in re.split(r"\n{2,}", content) if p.strip()]
                for para_text in paragraphs:
                    # bullets
                    if para_text.startswith('•'):
                        p = doc.add_paragraph(para_text[1:].strip(), style='List Bullet')
                    else:
                        p = doc.add_paragraph(para_text)
                    
                    # Apply consistent formatting to ALL paragraphs
                    for run in p.runs:
                        run.font.name = 'Times New Roman'
                        run.font.size = Pt(12)
                    p.paragraph_format.line_spacing = 1.5
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(6)
                    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            else:
                # placeholder if section missing
                p = doc.add_paragraph('Content to be added.')
                for run in p.runs:
                    run.font.name = 'Times New Roman'
                    run.font.size = Pt(12)
                p.paragraph_format.line_spacing = 1.5
                p.paragraph_format.space_before = Pt(0)
                p.paragraph_format.space_after = Pt(6)
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

            # Only add page break after major sections (not every section)
            # This prevents excessive blank pages
            if sec_title in ['Abstract', 'Literature Review', 'Conclusion', 'References']:
                doc.add_page_break()

        # Save the document
        doc.save(filename)
        logger.info(f"[OK] Report saved successfully to {filename}")

    def save_report_txt(self, filename="report.txt"):
        """Save the report in plain text format"""
        logger.info(f"Saving report to text file: {filename}")
        with open(filename, "w", encoding="utf-8") as f:
            # Write header
            f.write("=" * 80 + "\n")
            f.write(f"{self.project_title}\n")
            f.write("=" * 80 + "\n")
            f.write(f"Author: {self.author}\n")
            f.write(f"Affiliation: {self.affiliation}\n")
            f.write(f"Date: {self.date}\n")
            f.write("=" * 80 + "\n\n")
            
            # Write each section
            section_titles = {
                "title_and_keywords_generator": "TITLE AND KEYWORDS",
                "abstract_writer": "ABSTRACT",
                "introduction_writer": "INTRODUCTION",
                "literature_review_specialist": "LITERATURE REVIEW",
                "methodology_designer": "METHODOLOGY",
                "results_presenter": "RESULTS",
                "discussion_analyst": "DISCUSSION",
                "conclusion_writer": "CONCLUSION",
                "references_compiler": "REFERENCES"
            }
            
            for section_key, section_title in section_titles.items():
                content = self.sections.get(section_key, "")
                if content:
                    f.write(f"\n{section_title}\n")
                    f.write("-" * 80 + "\n")
                    f.write(f"{str(content)}\n")
                    f.write("\n" + "=" * 80 + "\n")
        
        logger.info(f"[OK] Report saved successfully to {filename}")

    def regenerate_section(self, section_name):
        agents = self.define_agents()
        section_map = {
            "abstract": "abstract_writer",
            "introduction": "introduction_writer",
            "literature review": "literature_review_specialist",
            "methodology": "methodology_designer",
            "results": "results_presenter",
            "discussion": "discussion_analyst",
            "conclusion": "conclusion_writer",
            "references": "references_compiler"
        }
        if section_name.lower() not in section_map:
            raise ValueError(f"Invalid section: {section_name}. Choose from {list(section_map.keys())}")
        
        tasks = self.define_tasks(agents)
        target_task = next(t for t in tasks if t.agent.role.lower().replace(" ", "_") == section_map[section_name.lower()])
        crew = Crew(agents=[target_task.agent], tasks=[target_task], verbose=True)
        result = crew.kickoff()[0]
        self.sections[section_map[section_name.lower()]] = result
        return result

# Example Usage
if __name__ == "__main__":
    try:
        project_title = "Generation of Rooftop Solar Energy Potential Map Using Machine Learning"
        project_description = "Predict rooftop solar energy generation potential using deep learning models on satellite images."
        
        # Optional: Set custom page limit (default is 15)
        PAGE_LIMIT = 15  # Adjust this to control document length
        
        report_generator = AutoReportGPT(project_title, project_description)
        report_generator.generate_report()
        
        # Save report to Word document with page limit
        report_generator.save_report_docx("solar_energy_report.docx", max_pages=PAGE_LIMIT)
        
        logger.info("\n" + "="*80)
        logger.info("[OK] REPORT GENERATION COMPLETE")
        logger.info("="*80)
        logger.info(f"Output file: solar_energy_report.docx")
        logger.info(f"Target pages: {PAGE_LIMIT}")
        logger.info("Log file: report_generation.log")
        logger.info("="*80)
        
    except Exception as e:
        logger.error(f"Error during report generation: {str(e)}", exc_info=True)
        raise