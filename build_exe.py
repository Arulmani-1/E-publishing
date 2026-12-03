import os
import subprocess
import sys
import playwright

# Get Playwright driver path
playwright_path = os.path.dirname(playwright.__file__)
driver_path = os.path.join(playwright_path, 'driver')

# Paths
base_dir = os.path.dirname(os.path.abspath(__file__))
templates_dir = os.path.join(base_dir, 'templates')
static_dir = os.path.join(base_dir, 'static')

cmd = [
    sys.executable, "-m", "PyInstaller",
    "--name=WordStylingApp",
    "--onefile",
    "--console", # Keep console so users see logs and know it's running
    f"--add-data={templates_dir};templates",
]

if os.path.exists(static_dir):
    cmd.append(f"--add-data={static_dir};static")
    
cmd.append(f"--add-data={driver_path};playwright/driver")

# Hidden imports for FastAPI and standard modules that PyInstaller might miss
hidden_imports = [
    "uvicorn.logging",
    "uvicorn.loops",
    "uvicorn.loops.auto",
    "uvicorn.protocols",
    "uvicorn.protocols.http",
    "uvicorn.protocols.http.auto",
    "uvicorn.protocols.websockets",
    "uvicorn.protocols.websockets.auto",
    "uvicorn.lifespan",
    "uvicorn.lifespan.on",
    "uvicorn.lifespan.off",
    "jinja2",
    "jinja2.ext",
    "docx",
    "playwright",
    "sse_starlette"
]

for imp in hidden_imports:
    cmd.extend(["--hidden-import", imp])

cmd.append("main.py")

print("Running PyInstaller with command:", " ".join(cmd))
subprocess.check_call(cmd)
print("Build complete! Check the 'dist' folder for WordStylingApp.exe")
