# AI Presentation Generator

## Overview

The AI Presentation Generator is a web-based application that automatically creates structured, professional PowerPoint presentations from a user-provided topic. It leverages large language models to generate slide content and organizes it into a clean, visually consistent format. The system also supports customizable themes, tones, and audience types to tailor presentations for different use cases.

## Features

* Automated slide generation based on any input topic
* Customizable number of slides, tone, and target audience
* Multiple visual themes for presentation styling
* Structured slide layout including title, content, and closing slides
* Speaker notes generation for each slide
* Real-time preview of generated slides
* Export to fully editable `.pptx` format

## Tech Stack

* Frontend: Streamlit
* Backend Logic: Python
* AI Integration: Groq API (LLM-based content generation)
* Presentation Generation: python-pptx

## Project Structure

```bash
ai-ppt-generator/
│
├── app.py                  # Streamlit entry point
├── config.py               # Themes, constants, and configuration
├── ai/
│   └── generator.py        # AI-based outline generation
├── ppt/
│   └── builder.py          # PowerPoint creation logic
├── ui/
│   ├── styles.py           # Custom CSS styling
│   └── components.py       # UI components and preview rendering
└── utils/
    └── helpers.py          # Utility functions (optional)
```

## Installation

1. Clone the repository:

```bash
git clone <repository-url>
cd ai-ppt-generator
```

2. Create a virtual environment:

```bash
python -m venv venv
source venv/bin/activate       # On Linux/Mac
venv\Scripts\activate          # On Windows
```

3. Install dependencies:

```bash
pip install -r requirements.txt
```

## Configuration

* Obtain a Groq API key from https://console.groq.com
* Provide the API key within the application interface when running

## Usage

1. Start the application:

```bash
streamlit run app.py
```

2. Enter a topic in the input field
3. Configure slide count, tone, audience, and theme
4. Generate the presentation
5. Preview the slides
6. Download the generated `.pptx` file

## Functional Workflow

1. User inputs topic and configuration parameters
2. AI model generates a structured slide outline in JSON format
3. The system parses the outline and renders a preview
4. The PowerPoint builder converts the outline into slides
5. The final presentation is exported as a downloadable file

## Key Components

### AI Generator

Handles prompt construction and communicates with the Groq API to generate slide content.

### PPT Builder

Uses python-pptx to construct slides with consistent layout, typography, and theme styling.

### UI Layer

Built with Streamlit, providing an interactive interface for input, preview, and export.


