"""
Word 转公众号推文 HTML 生成器 - FastAPI Web 应用
上传 docx → 自动生成 mixed 装饰模式 HTML → 预览 → 下载
"""

import os
import tempfile
import uuid
from pathlib import Path
from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import JSONResponse, HTMLResponse
from fastapi.staticfiles import StaticFiles
import uvicorn

from main import generate_article, OUTPUT_DIR

app = FastAPI(title="Word 转公众号推文生成器")

# 托管前端静态文件
WEB_DIR = Path(__file__).parent / "web"
app.mount("/static", StaticFiles(directory=str(WEB_DIR)), name="static")


@app.get("/", response_class=HTMLResponse)
async def index():
    """返回前端页面"""
    index_path = WEB_DIR / "index.html"
    return HTMLResponse(content=index_path.read_text(encoding="utf-8"))


@app.post("/api/generate")
async def generate(file: UploadFile = File(...)):
    """上传 Word 文档，生成公众号推文 HTML"""
    if not file.filename.endswith((".docx", ".doc")):
        raise HTTPException(status_code=400, detail="请上传 .docx 格式的 Word 文档")

    # 保存上传文件到临时目录
    tmp_dir = Path(tempfile.mkdtemp())
    docx_path = tmp_dir / file.filename
    with open(docx_path, "wb") as f:
        content = await file.read()
        f.write(content)

    # 生成 HTML
    output_filename = f"article_{uuid.uuid4().hex[:8]}.html"
    try:
        output_path = generate_article(str(docx_path), output_filename)
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

    # 读取生成的 HTML
    html_content = Path(output_path).read_text(encoding="utf-8")

    # 清理临时上传的 docx
    try:
        os.remove(docx_path)
    except OSError:
        pass

    return JSONResponse({
        "success": True,
        "html": html_content,
        "filename": output_filename,
    })


@app.get("/api/download/{filename}")
async def download(filename: str):
    """下载生成的 HTML 文件"""
    filepath = OUTPUT_DIR / filename
    if not filepath.exists():
        raise HTTPException(status_code=404, detail="文件不存在")

    html_content = filepath.read_text(encoding="utf-8")
    return HTMLResponse(
        content=html_content,
        headers={"Content-Disposition": f"attachment; filename={filename}"}
    )


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8000))
    uvicorn.run(app, host="0.0.0.0", port=port)
