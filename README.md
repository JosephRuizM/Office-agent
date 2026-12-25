# Autonomous AI Office Agent

An autonomous AI productivity agent built with Python and the **Google Gemini API** (`google-genai`). It uses **Function Calling (Tool Use)** and real-time web search to research topics and automatically generate formatted Microsoft Word, Excel, and PowerPoint files.

## Key Features

* **Autonomous Tool Orchestration:** Powered by `gemini-2.5-flash` with conversational memory (`chats.create`) to plan research steps and select the right document generation tool.
* **Real-Time Web Research:** Integrates DuckDuckGo search (`ddgs`) to gather up-to-date facts, statistics, and source URLs before drafting content.
* **Multi-Standard Word Generation (`python-docx`):** Dynamically formats `.docx` reports in English or Spanish according to academic and corporate standards:
  * **APA 7th Edition:** Title page, double spacing, first-line indentation, running page numbers, and hanging-indent references.
  * **IEEE:** Technical layout with justified text, numbered sections, and bracketed citations.
  * **Executive:** Clean corporate typography with custom color headers.
  * **MLA:** Left-aligned header block and *Works Cited* formatting.
* **Statistical Excel Workbooks (`openpyxl`):** Generates styled spreadsheets with frozen headers, number formatting, dynamic `=SUM()` formulas, and automated statistical charts (vertical bar, horizontal bar, histogram, or pie chart) selected based on data structure.
* **Automated PowerPoint Decks (`python-pptx`):** Builds 16:9 widescreen presentations with alternating layouts, concise bullet points, slide numbering, and automated image retrieval/conversion (`Pillow`) from DuckDuckGo and Wikimedia Commons.

## Project Architecture

```text
ai-office-agent/
├── main.py           # CLI entry point and user interaction loop
├── agents.py         # Gemini client setup, system instructions, and chat session
├── tools.py          # Modular Python tools for web search and Office file generation
├── requirements.txt  # Project dependencies
└── .env              # Environment variables (excluded from version control)
```

## Installation & Setup

1. **Clone the repository:**
   ```bash
   git clone https://github.com
   cd ai-office-agent
   ```

2. **Create and activate a virtual environment:**
   ```bash
   python -m venv .venv
   # Windows:
   .venv\Scripts\activate
   ```

3. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

4. **Configure your API key:**
   Create a `.env` file in the root directory and add your [Google AI Studio](https://google.com) API key:
   ```env
   GEMINI_API_KEY=your_api_key_here
   ```

5. **Run the agent:**
   ```bash
   python main.py
   ```
