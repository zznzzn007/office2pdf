# office2pdf

简单的 FastAPI 项目，用于把 Office 文件转换为 PDF（演示用占位实现）。

运行（Windows PowerShell）:

```powershell
python -m venv .venv; .\.venv\Scripts\Activate.ps1; pip install -r requirements.txt
uvicorn main:app --host 127.0.0.1 --port 8080 --reload
```

页面: http://127.0.0.1:8080/

说明：当前实现只是将文件复制并改为 .pdf 扩展名作为占位。要在 Windows 上实现真实转换，可以使用 pywin32 的 COM 调用或调用 LibreOffice headless 转换。测试使用 pytest。
