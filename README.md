# Medical Information Request Draft Generator

A Streamlit application that helps medical affairs teams draft professional responses to healthcare professional (HCP) questions using Claude AI.

## Features

- **Text Input for HCP Question**: Enter the healthcare professional's question
- **Optional Drug/Product Name**: Specify the relevant drug or product
- **AI-Powered Generation**: Uses Claude Sonnet 4 to generate professional medical responses
- **Structured Output**: Responses include:
  - Professional greeting
  - Response body
  - Key points (bullets)
  - References placeholder
  - Sign-off
- **Download Functionality**: Download generated responses as text files

## Prerequisites

- Python 3.8 or higher
- Anthropic API key ([Get one here](https://console.anthropic.com/))

## Setup Instructions

1. **Clone or download this repository**

2. **Create a virtual environment** (recommended):
   ```bash
   python -m venv venv
   ```

3. **Activate the virtual environment**:
   - Windows:
     ```bash
     venv\Scripts\activate
     ```
   - macOS/Linux:
     ```bash
     source venv/bin/activate
     ```

4. **Install dependencies**:
   ```bash
   pip install -r requirements.txt
   ```

5. **Set up environment variables**:
   - Copy `.env.example` to `.env`:
     ```bash
     copy .env.example .env
     ```
   - Open `.env` and add your Anthropic API key:
     ```
     ANTHROPIC_API_KEY=your_actual_api_key_here
     ```

## Running the Application

Start the Streamlit app:
```bash
streamlit run app.py
```

The application will open in your default web browser at `http://localhost:8501`

## Usage

1. Enter the HCP question in the text area
2. Optionally specify the drug/product name
3. Click "Generate Response" to create a professional draft
4. Review the generated response
5. Download the response if needed

## Project Structure

```
med-info-generator/
├── app.py              # Main Streamlit application
├── requirements.txt    # Python dependencies
├── .env.example        # Environment variables template
├── .gitignore         # Git ignore rules
└── README.md          # This file
```

## Model Information

This application uses the `claude-sonnet-4-20250514` model from Anthropic.

## Error Handling

The application includes error handling for:
- Missing API key
- API connection issues
- Empty input validation

## Notes

- Ensure your API key is kept secure and never committed to version control
- The `.env` file is automatically ignored by git
- Responses are generated using AI and should be reviewed by medical professionals before use

## License

This project is for internal use by medical affairs teams.
