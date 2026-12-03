import os
import sys
import json
import shutil
import asyncio
from typing import List
from fastapi import FastAPI, UploadFile, File, Request
from fastapi.responses import FileResponse, HTMLResponse
from fastapi.templating import Jinja2Templates
from sse_starlette.sse import EventSourceResponse  # type: ignore
import sys
import tempfile
from pathlib import Path
from threading import Thread
from processor import process_batch

app = FastAPI(title="Word Style Automation API")

if getattr(sys, 'frozen', False):
    # Running in a PyInstaller bundle
    BASE_DIR = Path(sys._MEIPASS)
    DATA_DIR = Path(tempfile.gettempdir()) / "WordStylingAutomation"
else:
    # Running normally
    BASE_DIR = Path(__file__).parent
    DATA_DIR = BASE_DIR

INPUT_FOLDER = DATA_DIR / "input"
OUTPUT_FOLDER = DATA_DIR / "output"
TEMPLATES_FOLDER = BASE_DIR / "templates"
TEMPLATES_FOLDER.mkdir(exist_ok=True)
templates = Jinja2Templates(directory=str(TEMPLATES_FOLDER))

# =======================================================
# Job State Management
# =======================================================
class JobState:
    def __init__(self):
        self.log_queue = []
        self.files = {}
        self.is_running = False
        self.zip_ready = False

job_state = JobState()

def emit_log(msg):
    if msg.strip():
        job_state.log_queue.append({"type": "log", "msg": msg.strip()})

def emit_status(filename, status):
    job_state.files[filename] = status
    job_state.log_queue.append({"type": "status", "filename": filename, "status": status})

# stdout interceptor to catch all prints in the background thread
class LoggerStdout:
    def __init__(self, original_stdout):
        self.original_stdout = original_stdout
        
    def write(self, data):
        if job_state.is_running and isinstance(data, str) and data.strip():
            emit_log(data)
        self.original_stdout.write(data)

    def flush(self):
        self.original_stdout.flush()

    def __getattr__(self, name):
        return getattr(self.original_stdout, name)

sys.stdout = LoggerStdout(sys.stdout)


def clear_folder(folder: Path):
    if not folder.exists():
        folder.mkdir(parents=True, exist_ok=True)
        return
    for item in folder.iterdir():
        if item.is_file():
            try: item.unlink()
            except: pass

@app.get("/", response_class=HTMLResponse)
def home(request: Request):
    return templates.TemplateResponse(request, "index.html")

@app.post("/upload")
async def upload_files(files: List[UploadFile] = File(...)):
    if job_state.is_running:
        return {"error": "A job is already running"}
    
    clear_folder(INPUT_FOLDER)
    clear_folder(OUTPUT_FOLDER)
    
    job_state.log_queue.clear()
    job_state.files.clear()
    job_state.zip_ready = False
    
    saved_files = []
    for file in files:
        if file.filename:
            file_path = INPUT_FOLDER / file.filename
            with open(file_path, "wb") as buffer:
                shutil.copyfileobj(file.file, buffer)
            job_state.files[file.filename] = "QUEUED"
            saved_files.append(file.filename)
            
    return {"message": "Files uploaded successfully", "files": saved_files}

def background_processor():
    emit_log("Initializing batch conversion...")
    
    try:
        process_batch(status_callback=emit_status)
        
        emit_log("Creating ZIP archive...")
        zip_filename = "Processed_Documents"
        zip_path = DATA_DIR / f"{zip_filename}.zip"
        if zip_path.exists():
            zip_path.unlink()
        shutil.make_archive(str(DATA_DIR / zip_filename), 'zip', str(OUTPUT_FOLDER))
        job_state.zip_ready = True
        emit_log("Batch conversion complete.")
    except Exception as e:
        emit_log(f"Fatal error: {e}")
    finally:
        job_state.is_running = False

@app.post("/start")
def start_batch():
    if job_state.is_running:
        return {"error": "Already running"}
    
    job_state.is_running = True
    job_state.zip_ready = False
    thread = Thread(target=background_processor)
    thread.start()
    return {"message": "Batch started"}

@app.get("/stream-logs")
async def stream_logs(request: Request):
    async def event_generator():
        last_index = 0
        while True:
            if await request.is_disconnected():
                break
                
            # Yield any new logs safely
            current_len = len(job_state.log_queue)
            while last_index < current_len:
                try:
                    log_item = job_state.log_queue[last_index]
                    yield {
                        "event": "message",
                        "data": json.dumps(log_item)
                    }
                except IndexError:
                    break
                last_index += 1
                
            # If job finished and we caught up, send finish event
            if not job_state.is_running and last_index >= len(job_state.log_queue):
                yield {
                    "event": "done",
                    "data": json.dumps({"zip_ready": job_state.zip_ready})
                }
                break
                
            await asyncio.sleep(0.5)
            
    return EventSourceResponse(event_generator())

@app.get("/download")
def download_zip():
    zip_path = DATA_DIR / "Processed_Documents.zip"
    if not zip_path.exists():
        return {"error": "ZIP not found"}
    return FileResponse(
        path=zip_path,
        media_type="application/zip",
        filename="Processed_Documents.zip",
        headers={
            "Cache-Control": "no-store, no-cache, must-revalidate, max-age=0",
            "Pragma": "no-cache",
            "Expires": "0"
        }
    )