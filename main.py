import asyncio
from fastapi import FastAPI, Request, UploadFile, File, HTTPException
from fastapi.responses import HTMLResponse, FileResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
import os
import uuid
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from pydantic import BaseModel
import win32com.client
import pythoncom
import logging
from win32com.client import Dispatch, DispatchEx
from pywintypes import com_error

BASE_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = BASE_DIR / "uploads"
OUTPUT_DIR = BASE_DIR / "outputs"
UPLOAD_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)


app = FastAPI()
templates = Jinja2Templates(directory=str(BASE_DIR / "templates"))

executor = ThreadPoolExecutor(max_workers=2)

# Configure logging
logging.basicConfig(level=logging.DEBUG, format='%(asctime)s - %(levelname)s - %(message)s')


def sync_convert_to_pdf(src_path: str, dest_path: str) -> None:
    """Convert Office files to PDF using pywin32 COM automation."""
    pythoncom.CoInitialize()  # Initialize COM library
    ext = Path(src_path).suffix.lower()
    try:
        logging.debug("Initializing Word application...")
        word = Dispatch("Word.Application")
        logging.debug("Word application initialized successfully.")

        word.DisplayAlerts = False

        logging.debug(f"Opening document: {src_path}")
        doc = word.Documents.Open(src_path)
        logging.debug("Document opened successfully.")

        logging.debug(f"Exporting document to PDF: {dest_path}")
        doc.SaveAs(dest_path, FileFormat=17)  # 17 corresponds to wdFormatPDF
        logging.debug("Document exported to PDF successfully.")

        doc.Close()
        word.Quit()
        logging.debug("Word application closed.")
    except com_error as e:
        logging.error(f"COM error occurred: {e}")
        raise
    except AttributeError as e:
        logging.error(f"Attribute error: {e}")
        raise
    except Exception as e:
        logging.error(f"An unexpected error occurred: {e}")
        raise


async def convert_file_async(src_path: str, dest_path: str) -> None:
    loop = asyncio.get_event_loop()
    await loop.run_in_executor(executor, sync_convert_to_pdf, src_path, dest_path)


@app.get("/", response_class=HTMLResponse)
async def index(request: Request):
    return templates.TemplateResponse("index.html", {"request": request})


@app.post("/upload")
async def upload(file: UploadFile = File(...)):
    filename = file.filename
    uid = uuid.uuid4().hex
    saved_name = f"{uid}_{filename}"
    out_path = UPLOAD_DIR / saved_name
    async with __import__("aiofiles").open(out_path, "wb") as aiofiles_open:
        content = await file.read()
        await aiofiles_open.write(content)
    # Return metadata to show filename to user
    return {"filename": filename, "saved": saved_name}


class ConvertRequest(BaseModel):
    saved_name: str


@app.post("/convert")
async def convert(request: ConvertRequest):
    saved_name = request.saved_name
    src = UPLOAD_DIR / saved_name
    if not src.exists():
        raise HTTPException(status_code=404, detail="uploaded file not found")
    dest_name = Path(saved_name).stem + ".pdf"
    dest = OUTPUT_DIR / dest_name
    await convert_file_async(str(src), str(dest))
    return {"output": dest_name}


@app.get("/download/{name}")
async def download(name: str):
    path = OUTPUT_DIR / name
    if not path.exists():
        raise HTTPException(status_code=404, detail="output not found")
    return FileResponse(path, filename=name)
