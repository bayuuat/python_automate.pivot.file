# Backend FastAPI - CR PONDS

## Menjalankan Lokal (tanpa Docker)
```bash
cd backend
pip install -r requirements.txt
uvicorn api:app --reload --host 0.0.0.0 --port 8000
```
Swagger UI: http://localhost:8000/docs

## Build & Run dengan Docker
```bash
cd backend
docker build -t ponds-api .
docker run --rm -p 8000:8000 ponds-api
```

## Endpoint
- POST `/api/cr-ponds/pivot`
  - Form-data `files`: upload 1+ file Excel (.xlsx/.xls)
  - Jika 1 file: mengembalikan 1 Excel pivot per username
  - Jika >1 file: mengembalikan 1 Excel gabungan (kolom menyamping per file)


