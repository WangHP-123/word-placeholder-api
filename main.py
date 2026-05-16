import re
import io
from typing import Dict
from fastapi import FastAPI, UploadFile, File
from fastapi.responses import JSONResponse
import docx

app = FastAPI()

def extract_placeholders(docx_file: bytes) -> Dict:
    doc = docx.Document(io.BytesIO(docx_file))
    all_text = []

    # 段落
    for para in doc.paragraphs:
        all_text.append(para.text)
    # 表格
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                all_text.append(cell.text)
    # 页眉页脚（遍历所有节）
    for section in doc.sections:
        header = section.header
        if header:
            for para in header.paragraphs:
                all_text.append(para.text)
        footer = section.footer
        if footer:
            for para in footer.paragraphs:
                all_text.append(para.text)

    full_text = "\n".join(all_text)
    matches = re.findall(r"\{\{(.*?)\}\}", full_text)

    count_dict = {}
    for m in matches:
        m = m.strip()
        if m:
            count_dict[m] = count_dict.get(m, 0) + 1

    return {
        "placeholders": list(count_dict.keys()),
        "details": [{"name": k, "count": v} for k, v in count_dict.items()],
        "total": len(matches)
    }

@app.post("/extract")
async def extract(file: UploadFile = File(...)):
    if not file.filename.lower().endswith(".docx"):
        return JSONResponse(status_code=400, content={"error": "仅支持 .docx 文件"})
    content = await file.read()
    try:
        result = extract_placeholders(content)
        return JSONResponse(result)
    except Exception as e:
        return JSONResponse(status_code=500, content={"error": f"解析失败: {str(e)}"})