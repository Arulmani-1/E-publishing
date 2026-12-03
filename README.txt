================================================================================
WORD STYLE AUTOMATION TOOL
================================================================================

Description
-----------
This application automates the styling and formatting of Word documents. It runs as a local web server with a user-friendly interface that allows you to upload multiple documents, process them in bulk, and download the styled results in a ZIP archive.

Features
--------
- Batch processing of Word documents.
- Real-time logging and status tracking via a web dashboard.
- Packaged as a standalone executable for easy distribution.
- Utilizes python-docx, pywin32, and Playwright for robust processing.
- Note: This software is subject to a 20-day expiration license (Valid until October 31, 2026).

Usage (Standalone Executable)
-----------------------------
1. Double-click the generated `WordStylingApp.exe`.
2. The application will start a local server and automatically open your default web browser to `http://127.0.0.1:8055`.
   (If port 8055 is in use, it will automatically find an available port).
3. On the first run, it will automatically check for and install the necessary Playwright Chromium browser.
4. Upload your `.docx` files via the web interface.
5. Click "Start" to begin the batch conversion process.
6. Once complete, click the "Download ZIP" button to retrieve your styled documents.

Usage (From Source)
-------------------
Prerequisites:
- Python 3.8+
- Install requirements: `pip install fastapi uvicorn python-docx pywin32 python-multipart playwright`
- Run Playwright setup: `playwright install chromium`

To run the application:
`python main.py`

Project Structure
-----------------
- main.py      : The entry point. Handles port allocation, Playwright installation, license expiration check, and launches the FastAPI server.
- app.py       : The FastAPI application. Manages API endpoints for file uploads, job state management, Server-Sent Events (SSE) for logs, and triggers the processor.
- processor.py : The core document processing script containing the styling logic.
- build_exe.py : PyInstaller build script to package the application into a standalone executable.
- templates/   : Contains the frontend HTML/JS for the user interface.
- static/      : Any static assets (CSS, images) used by the frontend.

Troubleshooting
---------------
- Browser fails to open: You can manually navigate to `http://127.0.0.1:8055` in your browser. Look at the console output to verify the port if 8055 was occupied.
- License Expired: If you receive a "LICENSE EXPIRED" message in the console, the 30-day trial has concluded. Contact the developer for a renewal.
