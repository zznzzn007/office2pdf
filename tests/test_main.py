import pytest
from fastapi.testclient import TestClient
from main import app
from io import BytesIO
from docx import Document

client = TestClient(app)

def test_index():
    response = client.get("/")
    assert response.status_code == 200
    assert "Office to PDF" in response.text

def test_upload():
    file_content = b"dummy content"
    response = client.post("/upload", files={"file": ("test.docx", file_content)})
    assert response.status_code == 200
    assert "saved" in response.json()

def test_convert():
    # Create a valid .docx file in memory
    doc = Document()
    doc.add_heading("Test Document", level=1)
    doc.add_paragraph("This is a paragraph in the test document.")
    doc.add_table(rows=2, cols=2).cell(0, 0).text = "Table Cell"
    file_stream = BytesIO()
    doc.save(file_stream)
    file_stream.seek(0)

    # Mock upload first
    upload_response = client.post("/upload", files={"file": ("test.docx", file_stream)})
    saved_name = upload_response.json()["saved"]

    # Convert
    convert_response = client.post("/convert", json={"saved_name": saved_name})
    assert convert_response.status_code == 200
    assert "output" in convert_response.json()

def test_download():
    # Mock upload and convert first
    file_content = b"dummy content"
    upload_response = client.post("/upload", files={"file": ("test.docx", file_content)})
    saved_name = upload_response.json()["saved"]
    convert_response = client.post("/convert", json={"saved_name": saved_name})
    output_name = convert_response.json()["output"]

    # Download
    download_response = client.get(f"/download/{output_name}")
    assert download_response.status_code == 200
    assert download_response.content == file_content