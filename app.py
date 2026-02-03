import os
import shutil
import tempfile

from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import FileResponse, JSONResponse

from processor import procesar_reporte

app = FastAPI(title="API Macro Excel - Consulta Aulas Docentes")

OUTPUT_ROOT = os.path.join(os.path.dirname(__file__), "output")


@app.get("/")
def root():
    return {"ok": True, "service": "api_macroExcel"}


@app.post("/procesar")
async def procesar(file: UploadFile = File(...), devolver: str = "xlsx"):
    """
    POST /procesar
    - Recibe un Excel (.xlsx/.xlsm) por multipart/form-data
    - Genera XLSX/CSV
    - Devuelve el XLSX en binario (por defecto)
    Query:
      - devolver=xlsx (default)
      - devolver=json (devuelve conteos)
    """

    filename = (file.filename or "").lower()
    if not (filename.endswith(".xlsx") or filename.endswith(".xlsm")):
        raise HTTPException(status_code=400, detail="Sube un archivo .xlsx o .xlsm")

    tmp_dir = tempfile.mkdtemp(prefix="api_macroExcel_")

    try:
        input_path = os.path.join(tmp_dir, file.filename or "input.xlsx")
        with open(input_path, "wb") as f:
            f.write(await file.read())

        result = procesar_reporte(input_path, OUTPUT_ROOT)

        if devolver == "json":
            return JSONResponse(
                {"ok": True, "counts": result["counts"], "base_name": result["base_name"]}
            )

        xlsx_path = result["xlsx_path"]
        return FileResponse(
            xlsx_path,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=os.path.basename(xlsx_path),
        )

    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error interno: {e}")
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
