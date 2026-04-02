import zipfile
import shutil
from pathlib import Path
from typing import List

from fastapi import FastAPI, HTTPException, UploadFile, File
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse

from app.script import (
    get_excel_files,
    merge_numeric_cells,
)

INPUT_DIR = Path("/data/input")
OUTPUT_DIR = Path("/data/output")

app = FastAPI(title="Excel Processor API")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"],
)


def ensure_input_dir():
    INPUT_DIR.mkdir(parents=True, exist_ok=True)


def ensure_output_dir():
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)


def clear_output():
    ensure_output_dir()
    for f in OUTPUT_DIR.glob("*"):
        if f.is_file():
            f.unlink()


def clear_input():
    ensure_input_dir()
    for f in INPUT_DIR.glob("*"):
        if f.is_file():
            f.unlink()


def create_zip(zip_path: Path):
    ensure_output_dir()
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as z:
        for file in OUTPUT_DIR.glob("*.xlsx"):
            z.write(file, arcname=file.name)


@app.post("/upload")
def upload_files(files: List[UploadFile] = File(...)):
    ensure_input_dir()

    saved_files = []

    try:
        for file in files:
            if not file.filename:
                continue

            file_path = INPUT_DIR / file.filename

            with open(file_path, "wb") as buffer:
                shutil.copyfileobj(file.file, buffer)

            saved_files.append(file.filename)

        if not saved_files:
            raise HTTPException(status_code=400, detail="Файлы не были загружены")

        return {
            "status": "uploaded",
            "files": saved_files,
        }

    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))


@app.post("/process")
def process_files():
    if not INPUT_DIR.exists():
        raise HTTPException(status_code=400, detail="Папка /data/input не найдена")

    try:
        clear_output()

        files = get_excel_files(str(INPUT_DIR))
        if not files:
            raise ValueError("Нет файлов для обработки")

        output_file = OUTPUT_DIR / "result.xlsx"

        merge_numeric_cells(
            files=files,
            output_file=str(output_file),
        )

        if not output_file.exists():
            raise ValueError("Итоговый Excel-файл не был создан")

        return {
            "status": "ok",
            "message": "Обработка завершена",
            "file": output_file.name,
        }

    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))


@app.post("/process-and-zip")
def process_and_zip():
    if not INPUT_DIR.exists():
        raise HTTPException(status_code=400, detail="Папка /data/input не найдена")

    try:
        clear_output()

        files = get_excel_files(str(INPUT_DIR))
        if not files:
            raise ValueError("Нет файлов для обработки")

        output_file = OUTPUT_DIR / "result.xlsx"

        merge_numeric_cells(
            files=files,
            output_file=str(output_file),
        )

        if not output_file.exists():
            raise ValueError("Итоговый Excel-файл не был создан")

        zip_path = OUTPUT_DIR / "result.zip"
        create_zip(zip_path)

        if not zip_path.exists():
            raise ValueError("ZIP-файл не был создан")

        return FileResponse(
            path=str(zip_path),
            filename="result.zip",
            media_type="application/zip",
        )

    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))


@app.get("/download/{filename}")
def download_file(filename: str):
    file_path = OUTPUT_DIR / filename

    if not file_path.exists():
        raise HTTPException(status_code=404, detail=f"Файл {filename} не найден")

    if filename.endswith(".zip"):
        media_type = "application/zip"
    else:
        media_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

    return FileResponse(
        path=str(file_path),
        filename=filename,
        media_type=media_type,
    )


@app.post("/reset")
def reset_all():
    clear_input()
    clear_output()
    return {"status": "reset done"}


@app.get("/health")
def health():
    return {
        "status": "ok",
        "input_dir": str(INPUT_DIR),
        "output_dir": str(OUTPUT_DIR),
        "input_exists": INPUT_DIR.exists(),
        "output_exists": OUTPUT_DIR.exists(),
    }