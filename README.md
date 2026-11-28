# AI Study Notes & Q&A Assistant

Streamlit web application powered by Google Gemini (`google-genai`) that summarizes study notes, extracts key bullet points, generates exam Q&A from `.txt`, `.md`, `.pdf`, `.docx`, or pasted text, and exports formatted `.pdf`, `.docx`, `.md`, and `.txt` study guides.

## Local Setup

1. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```
2. Create a `.env` file in the project root:
   ```env
   GEMINI_API_KEY=your_gemini_api_key_here
   ```
3. Run the app:
   ```bash
   streamlit run app.py
   ```

## Deploying to Streamlit Community Cloud

1. Connect this repository in Streamlit Community Cloud and set **Main file path** to `app.py`.
2. In **App settings -> Secrets**, add:
   ```toml
   GEMINI_API_KEY = "your_gemini_api_key_here"
   ```
3. Deploy.
