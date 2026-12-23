# Noteflow.
# StudyDesk (NotebookLM-style app)

Features: YouTube to short podcast, exam quizzes, notes and flashcards, chat with a file, targeted minutes editor.

## Get an API key
Create a free key at https://aistudio.google.com/apikey

## Deploy
1. Make a GitHub repository and upload `app.py`, `requirements.txt` and `README.md`.
2. Go to https://share.streamlit.io, choose **Create app** and select your repository, with `app.py` as the main file.
3. Under **Advanced settings > Secrets** paste:

       GEMINI_API_KEY = "your-key-here"

4. Click **Deploy**.

## Run on your computer
    pip install -r requirements.txt
Create `.streamlit/secrets.toml` containing the same key line, then:

    streamlit run app.py

Never upload your key or `secrets.toml` to GitHub.

## Limits
- YouTube videos must be public. Very long videos can hit free-tier limits.
- The editor works on `.docx` only. Always review the file before using it officially.
- Do not upload confidential documents on a free API key.
