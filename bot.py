import os
import json
import shutil
import asyncio
import pandas as pd
from contextlib import asynccontextmanager
from fastapi import FastAPI, UploadFile, File, BackgroundTasks
from mail_listener import check_mail_loop
from robot_logic import start_search, process_json_task

@asynccontextmanager
async def lifespan(app: FastAPI):
    print("[SYSTEM] Запуск робота и слушателя почты...")
    task = asyncio.create_task(check_mail_loop())
    yield
    print("[SYSTEM] Остановка робота...")
    task.cancel()

app = FastAPI(title="Робот-Закупщик v1.0", lifespan=lifespan)

os.makedirs("uploads", exist_ok=True)
os.makedirs("reports", exist_ok=True)

def run_robot_logic(file_path: str):
    try:
        if file_path.lower().endswith(".json"):
            with open(file_path, "r", encoding="utf-8") as f:
                task_data = json.load(f)
            process_json_task(task_data)
            return

        df = pd.read_excel(file_path, header=None)
        queries = df[0].dropna().astype(str).tolist()
        
        exclusions = []
        if df.shape[1] > 1:
            exclusions = [e.lower() for e in df[1].dropna().astype(str).tolist()]
        
        print(f"[ЛОГИКА] Запросов: {len(queries)}, Исключений: {len(exclusions)}")
        
        if queries:
            start_search(queries, exclusions)
            
    except Exception as e:
        print(f"[ЛОГИКА] Ошибка: {e}")

@app.post("/upload-task/")
async def upload_task(background_tasks: BackgroundTasks, file: UploadFile = File(...)):
    file_path = os.path.join("uploads", f"temp_{file.filename}")
    with open(file_path, "wb") as buffer:
        shutil.copyfileobj(file.file, buffer)
    
    background_tasks.add_task(run_robot_logic, file_path)
    return {"status": "Робот запущен! Отчет будет отправлен на почту и сохранен в папке reports."}

@app.get("/")
async def root():
    return {"message": "Управление роботом доступно по адресу /docs"}

if __name__ == "__main__":
    import uvicorn

    os.system('cls' if os.name == 'nt' else 'clear')
    print("=" * 50)
    print("        РОБОТ-ЗАКУПЩИК УСПЕШНО ЗАПУЩЕН")
    print("=" * 50)
    print("\n>>> Робот автоматически слушает почту Procurement@sladunitsa.ru")
    print(">>> Для ручного запуска перейдите по ссылке: http://127.0.0.1:8000/docs")
    print("\n" + "=" * 50)
    print("ЛОГИ РАБОТЫ:")
    
    uvicorn.run(app, host="0.0.0.0", port=8000, log_level="error")
# uvicorn bot:app --reload
# http://127.0.0.1:8000/docs 