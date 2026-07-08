import sys
import base64
import json
from io import BytesIO
from datetime import datetime
from pathlib import Path

from fastapi import FastAPI, File, Header, UploadFile, HTTPException
from fastapi.responses import Response
from openai import OpenAI
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

app = FastAPI()

SYSTEM_PROMPT = """당신은 도서 영수증 분석 전문가입니다.
영수증 이미지에서 도서 구매 정보를 추출하고 분류해주세요.

각 도서에 대해 다음 정보를 추출하세요:
- book_title: 도서명
- price: 가격 (숫자만, 원 단위)
- category: 도서 분류 (아래 중 하나)
  문학/소설, 경영/경제, IT/컴퓨터, 자기계발, 인문/사회,
  과학/기술, 예술/문화, 교육/학습, 아동/청소년, 기타

반드시 아래 JSON 형식으로만 응답하세요. 다른 텍스트는 포함하지 마세요:
{
  "books": [
    {
      "book_title": "도서명",
      "price": 숫자,
      "category": "분류"
    }
  ]
}"""


def extract_books(api_key: str, image_bytes: bytes, content_type: str) -> list[dict]:
    base64_image = base64.b64encode(image_bytes).decode("utf-8")
    mime = content_type if content_type in ("image/jpeg", "image/png", "image/webp", "image/gif") else "image/jpeg"

    client = OpenAI(api_key=api_key)
    response = client.chat.completions.create(
        model="gpt-4o-mini",
        messages=[
            {"role": "system", "content": SYSTEM_PROMPT},
            {
                "role": "user",
                "content": [
                    {"type": "text", "text": "이 영수증 이미지에서 도서 구매 정보를 추출해주세요."},
                    {
                        "type": "image_url",
                        "image_url": {"url": f"data:{mime};base64,{base64_image}"},
                    },
                ],
            },
        ],
        temperature=0,
        max_tokens=4096,
    )

    raw = response.choices[0].message.content.strip()
    if raw.startswith("```"):
        raw = raw.split("\n", 1)[1].rsplit("```", 1)[0].strip()

    data = json.loads(raw)
    return data.get("books", [])


def _apply_header_style(ws, col_count: int):
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )
    for col in range(1, col_count + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border


def generate_excel(books: list[dict]) -> bytes:
    wb = Workbook()

    ws_list = wb.active
    ws_list.title = "도서 목록"
    ws_list.append(["번호", "도서명", "가격", "분류"])
    _apply_header_style(ws_list, 4)

    for idx, book in enumerate(books, 1):
        ws_list.append([idx, book["book_title"], book["price"], book["category"]])

    ws_list.column_dimensions["A"].width = 8
    ws_list.column_dimensions["B"].width = 40
    ws_list.column_dimensions["C"].width = 15
    ws_list.column_dimensions["D"].width = 15

    for row in range(2, ws_list.max_row + 1):
        ws_list.cell(row=row, column=3).number_format = "#,##0"
        ws_list.cell(row=row, column=1).alignment = Alignment(horizontal="center")
        ws_list.cell(row=row, column=4).alignment = Alignment(horizontal="center")

    ws_summary = wb.create_sheet("분류별 요약")
    ws_summary.append(["분류", "권수", "합계 금액"])
    _apply_header_style(ws_summary, 3)

    category_map: dict[str, dict] = {}
    for book in books:
        cat = book["category"]
        if cat not in category_map:
            category_map[cat] = {"count": 0, "total": 0}
        category_map[cat]["count"] += 1
        category_map[cat]["total"] += book["price"]

    total_count = 0
    total_price = 0
    for cat, info in sorted(category_map.items()):
        ws_summary.append([cat, info["count"], info["total"]])
        total_count += info["count"]
        total_price += info["total"]

    summary_last_row = ws_summary.max_row + 1
    ws_summary.append(["합계", total_count, total_price])
    for col in range(1, 4):
        ws_summary.cell(row=summary_last_row, column=col).font = Font(bold=True)

    ws_summary.column_dimensions["A"].width = 15
    ws_summary.column_dimensions["B"].width = 10
    ws_summary.column_dimensions["C"].width = 18

    for row in range(2, ws_summary.max_row + 1):
        ws_summary.cell(row=row, column=2).alignment = Alignment(horizontal="center")
        ws_summary.cell(row=row, column=3).number_format = "#,##0"

    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


@app.post("/api/extract")
async def extract(
    file: UploadFile = File(...),
    x_api_key: str = Header(..., alias="X-API-Key"),
):
    if not x_api_key or not x_api_key.startswith("sk-"):
        raise HTTPException(status_code=400, detail="유효한 OpenAI API Key를 입력해주세요.")

    content_type = file.content_type or "image/jpeg"
    allowed = ("image/jpeg", "image/png", "image/webp", "image/gif", "application/pdf")
    if content_type not in allowed:
        raise HTTPException(status_code=400, detail=f"지원하지 않는 파일 형식입니다: {content_type}")

    image_bytes = await file.read()
    if not image_bytes:
        raise HTTPException(status_code=400, detail="빈 파일입니다.")

    try:
        books = extract_books(x_api_key, image_bytes, content_type)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"AI 분석 중 오류가 발생했습니다: {str(e)}")

    if not books:
        raise HTTPException(status_code=422, detail="영수증에서 도서 정보를 찾을 수 없습니다.")

    excel_bytes = generate_excel(books)
    filename = f"도서목록_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

    return Response(
        content=excel_bytes,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )
