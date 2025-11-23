import os
from typing import Optional
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from sqlalchemy import create_engine
from functions.processing import load_dataset, load_excel_sheet_names, load_excel_specific_sheet, save_to_db

app = FastAPI(title="Singularity Data Ingestion API")

# Configurar CORS (para que Next.js pueda llamar a esta API)
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],  # En prod cambiar por dominio real del frontend
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Configuración de Base de Datos
# Busca variable de entorno DATABASE_URL, si no usa sqlite local
DB_URL = os.getenv("DATABASE_URL", "sqlite:///singularity_mvp.db")
engine = create_engine(DB_URL)

@app.get("/")
def read_root():
    return {"status": "ok", "service": "Singularity Backend"}

@app.post("/inspect")
async def inspect_file(file: UploadFile = File(...)):
    """
    Devuelve metadatos del archivo. 
    Si es Excel, devuelve la lista de hojas.
    """
    content = await file.read()
    filename = file.filename.lower()
    
    if filename.endswith(('.xls', '.xlsx')):
        try:
            sheets = load_excel_sheet_names(content)
            return {"type": "excel", "sheets": sheets}
        except Exception as e:
            raise HTTPException(status_code=400, detail=f"Error leyendo Excel: {str(e)}")
            
    return {"type": "other", "sheets": []}

@app.post("/upload")
async def upload_file(
    file: UploadFile = File(...),
    table_name: str = Form(...),
    source_name: str = Form("api_upload"),
    sheet_name: Optional[str] = Form(None),
    clean_duplicates: bool = Form(False)
):
    """
    Recibe un archivo y lo carga a la base de datos.
    """
    try:
        content = await file.read()
        
        # Determinar si necesitamos cargar una hoja específica
        if sheet_name and file.filename.lower().endswith(('.xls', '.xlsx')):
            df = load_excel_specific_sheet(content, sheet_name)
        else:
            df = load_dataset(content, file.filename)
            
        # Guardar en BD
        result = save_to_db(
            df=df,
            engine=engine,
            table_name=table_name,
            source_name=source_name,
            sheet_name=sheet_name,
            clean_duplicates_after=clean_duplicates
        )
        
        return result
        
    except Exception as e:
        import traceback
        traceback.print_exc()
        raise HTTPException(status_code=500, detail=str(e))
