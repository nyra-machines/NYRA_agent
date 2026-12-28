# NYRA_agent
Nyra agent is an AI-powered,cyberpunk style, Excel Add-in that lets you control, format, and automate spreadsheets using natural language (English or Greek) via a custom 1-click Ribbon button.
Details:

A free, AI-powered Excel Add-in that gives you **live, real-time interaction directly inside Microsoft Excel**. Edit, format, analyze, and automate your active workbook using natural language (English, Greek, or Greeklish) from a custom 1-click Ribbon button.

You will need a Groq API key (takes 1 minute, no credit card required) to power the AI assistant. You can get one at [console.groq.com](https://console.groq.com) and paste it when prompted on first launch.

<img width="724" height="637" alt="NYRA" src="https://github.com/user-attachments/assets/b9eda0ed-4915-400c-b3c5-5ff0ac323659" />


## Installation (Recommended — 1-File Add-in)

1. Download **`NYRA_AI.xlam`** from this repository.
2. Open Microsoft Excel.
3. Go to **File → Options → Add-ins**.
4. At the bottom, next to **Manage:** select **Excel Add-ins** and click **Go...**.
5. Click **Browse...**, select **`NYRA_AI.xlam`**, make sure the box is checked, and click **OK**.
6. A new **`NYRA AI`** tab with a 1-click button will now appear automatically in your Excel Ribbon for every workbook you open.

### First-Time Setup (Groq API Key)
1. Go to [console.groq.com](https://console.groq.com) and sign in.
2. Click **API Keys → Create API Key**, copy the key (starts with `gsk_...`).
3. Click the **NYRA AI** button in Excel and run your first command.
4. Paste your `gsk_...` API key when prompted (you only have to do this once).

## Repository Structure

- `NYRA_AI.xlam` — Ready-to-use Excel Add-in with custom Ribbon UI & icon.
- `Module1.bas` — Core VBA execution engine, Groq API client, and Ribbon callback[cite: 6].
- `UserForm1.frm` / `UserForm1.frx` — Floating chat UI[cite: 8, 9].

## Privacy & Disclaimer

- Your API key is stored locally on your machine using `SaveSetting` and is never uploaded or shared.
- When you send a command, the AI assistant scans a small context of the active sheet (cell addresses, sample values, and colors) to accurately execute your instructions.

Made by **NYRA machines**
