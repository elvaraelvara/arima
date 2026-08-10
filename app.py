import os
import shutil
import uuid
import base64

from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import HTMLResponse, FileResponse, Response

from model import generate_forecast_from_excel

app = FastAPI(title="ARIMA TOOLS")

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
UPLOAD_DIR = os.path.join(BASE_DIR, "uploads")
OUTPUT_DIR = os.path.join(BASE_DIR, "outputs")

os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

FAVICON_BYTES = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAABAAAAAQCAQAAAC1+jfqAAAAcklEQVR4AWP4//8/Azbw////"
    "fwYsgAmGgYGB4T8DA8P/fxkYGP7///9/BgYGRgYGBv4PDAwM/xkYGP7///9/BgaG/4MDAwP/"
    "GhgY/v///38GBob/gwMDA/8aGBj+////fwYGhv+DAwMD/xoYGP7///9/BlQAAJ1zG0Y8m4Wb"
    "AAAAAElFTkSuQmCC"
)

HTML_PAGE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>ARIMA TOOLS</title>
    <link rel="icon" href="/favicon.ico" type="image/x-icon">
    <style>
        * {
            box-sizing: border-box;
        }

        body {
            margin: 0;
            font-family: Inter, Arial, sans-serif;
            background: linear-gradient(180deg, #0b1220 0%, #111827 100%);
            min-height: 100vh;
            color: #e5e7eb;
        }

        .wrapper {
            max-width: 780px;
            margin: 0 auto;
            padding: 28px 16px 22px;
        }

        .top-text {
            text-align: center;
            font-size: 15px;
            color: #dbeafe;
            margin-bottom: 18px;
            line-height: 1.6;
        }

        .card {
            background: #2b3444;
            border: 1px solid rgba(255,255,255,0.08);
            border-radius: 28px;
            padding: 34px 32px 34px;
            box-shadow: 0 10px 28px rgba(0,0,0,0.28);
        }

        h1 {
            margin: 0 0 18px 0;
            font-size: 24px;
            font-weight: 800;
            color: #ffffff;
        }

        .desc {
            margin: 0 0 26px 0;
            color: #d1d5db;
            font-size: 16px;
            line-height: 1.8;
            max-width: 620px;
        }

        .upload-box {
            border: 2px dashed rgba(148,163,184,0.35);
            border-radius: 24px;
            padding: 26px 26px 28px;
            background: rgba(255,255,255,0.02);
            margin-bottom: 22px;
        }

        .upload-box label {
            display: block;
            font-size: 16px;
            font-weight: 700;
            color: #f3f4f6;
            margin-bottom: 14px;
        }

        .file-input-wrap {
            background: rgba(255,255,255,0.08);
            border: 1px solid rgba(255,255,255,0.10);
            border-radius: 16px;
            padding: 16px;
        }

        input[type="file"] {
            width: 100%;
            color: #e5e7eb;
            font-size: 15px;
        }

        .filename {
            margin-top: 14px;
            color: #dbeafe;
            font-size: 14px;
            min-height: 20px;
        }

        .actions {
            margin-top: 22px;
            display: flex;
            flex-wrap: wrap;
            gap: 12px;
        }

        button {
            border: none;
            border-radius: 16px;
            padding: 15px 24px;
            font-size: 15px;
            font-weight: 700;
            color: white;
            cursor: pointer;
            background: linear-gradient(135deg, #3b82f6, #2563eb);
            box-shadow: 0 14px 30px rgba(37,99,235,0.35);
        }

        button:hover {
            opacity: 0.96;
        }

        button:disabled {
            opacity: 0.65;
            cursor: not-allowed;
        }

        .download-link {
            display: none;
            align-items: center;
            justify-content: center;
            padding: 15px 24px;
            border-radius: 16px;
            font-size: 15px;
            font-weight: 700;
            color: white;
            text-decoration: none;
            background: linear-gradient(135deg, #22c55e, #16a34a);
            box-shadow: 0 14px 30px rgba(22,163,74,0.30);
        }

        .status {
            margin-top: 16px;
            min-height: 24px;
            color: #cbd5e1;
            font-size: 14px;
            line-height: 1.6;
            font-weight: 600;
        }

        .steps {
            margin: 10px 0 0 0;
            padding-left: 28px;
            color: #d1d5db;
        }

        .steps li {
            margin-bottom: 14px;
            line-height: 1.7;
            font-size: 16px;
        }

        @media (max-width: 640px) {
            .card {
                padding: 24px 20px 26px;
                border-radius: 22px;
            }

            .upload-box {
                padding: 20px;
            }

            h1 {
                font-size: 22px;
            }

            .desc,
            .steps li {
                font-size: 15px;
            }
        }
    </style>
</head>
<body>
    <div class="wrapper">
        <div class="top-text">
            Forecast output, confidence intervals, and formatted Excel results.
        </div>

        <div class="card">
            <h1>Upload & Process</h1>
            <p class="desc">
                This tool reads the uploaded Excel file, runs ARIMA forecasting for each variable,
                and generates a formatted Excel workbook containing the input data and forecast output.
            </p>

            <div class="upload-box">
                <label for="fileInput">Select Excel File</label>

                <div class="file-input-wrap">
                    <input type="file" id="fileInput" accept=".xlsx,.xls">
                </div>

                <div class="filename" id="fileName">No file selected.</div>

                <div class="actions">
                    <button id="uploadBtn" onclick="uploadFile()">Upload & Process</button>
                    <a id="downloadLink" class="download-link" href="#">Download Output</a>
                </div>

                <div class="status" id="status"></div>
            </div>

            <ol class="steps">
                <li>Upload a historical Excel file.</li>
                <li>The system runs ARIMA forecasting for each variable.</li>
                <li>The system generates a formatted Excel output file.</li>
                <li>Download the final result in Excel format.</li>
            </ol>
        </div>
    </div>

    <script>
        const fileInput = document.getElementById("fileInput");
        const fileName = document.getElementById("fileName");
        const statusText = document.getElementById("status");
        const downloadLink = document.getElementById("downloadLink");
        const uploadBtn = document.getElementById("uploadBtn");

        fileInput.addEventListener("change", () => {
            if (fileInput.files.length > 0) {
                fileName.textContent = "Selected file: " + fileInput.files[0].name;
            } else {
                fileName.textContent = "No file selected.";
            }
        });

        async function uploadFile() {
            if (!fileInput.files.length) {
                statusText.textContent = "Please select an Excel file first.";
                downloadLink.style.display = "none";
                return;
            }

            const selectedFile = fileInput.files[0];
            const formData = new FormData();
            formData.append("file", selectedFile);

            statusText.textContent = "Processing forecast... please wait.";
            downloadLink.style.display = "none";
            uploadBtn.disabled = true;
            uploadBtn.textContent = "Processing...";

            try {
                const response = await fetch("/forecast", {
                    method: "POST",
                    body: formData
                });

                const result = await response.json();

                if (!response.ok) {
                    throw new Error(result.detail || "An error occurred.");
                }

                statusText.textContent = result.message;
                downloadLink.href = result.download_url;
                downloadLink.style.display = "inline-flex";
                downloadLink.textContent = "Download Excel Output";
            } catch (err) {
                statusText.textContent = "Error: " + err.message;
                downloadLink.style.display = "none";
            } finally {
                uploadBtn.disabled = false;
                uploadBtn.textContent = "Upload & Process";
            }
        }
    </script>
</body>
</html>
"""


@app.get("/", response_class=HTMLResponse)
def home():
    return HTML_PAGE


@app.get("/favicon.ico")
def favicon():
    return Response(content=FAVICON_BYTES, media_type="image/x-icon")


@app.post("/forecast")
async def forecast_file(file: UploadFile = File(...)):
    if not file.filename:
        raise HTTPException(status_code=400, detail="No file was selected.")

    if not file.filename.lower().endswith((".xlsx", ".xls")):
        raise HTTPException(status_code=400, detail="File must be an Excel file (.xlsx or .xls).")

    file_id = str(uuid.uuid4())
    input_path = os.path.join(UPLOAD_DIR, f"{file_id}_{file.filename}")
    output_filename = f"{file_id}_ARIMA_TOOLS_output.xlsx"
    output_path = os.path.join(OUTPUT_DIR, output_filename)

    try:
        with open(input_path, "wb") as buffer:
            shutil.copyfileobj(file.file, buffer)

        generate_forecast_from_excel(
            input_file_path=input_path,
            output_file_path=output_path,
            threshold=0.05,
            max_iterations=10,
            reduce_data_by=2,
            forecast_horizon=36
        )

        return {
            "success": True,
            "message": "ARIMA TOOLS successfully generated the forecast. You can now download the Excel output.",
            "download_url": f"/download/{output_filename}"
        }

    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.get("/download/{filename}")
def download_file(filename: str):
    file_path = os.path.join(OUTPUT_DIR, filename)

    if not os.path.exists(file_path):
        raise HTTPException(status_code=404, detail="Output file not found.")

    return FileResponse(
        path=file_path,
        filename=filename,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )