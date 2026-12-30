"""
파일합치기 API 라우터
- 1단계 체크리스트·2단계 정산검증 업로드 포맷의 엑셀 여러 개를 하나로 병합
"""
import uuid
from io import BytesIO
from typing import List
from urllib.parse import quote

from fastapi import APIRouter, UploadFile, File, HTTPException
from fastapi.responses import StreamingResponse

from app.services.merge_service import merge_settlement_files

router = APIRouter()

# 병합 결과(엑셀 바이트) 임시 보관 — 로컬 단일 사용자 앱이라 메모리 캐시로 충분
_merge_cache: dict[str, dict] = {}


def _check_ext(filename: str):
    if not filename.lower().endswith((".xlsx", ".xls")):
        raise HTTPException(400, f"엑셀 파일(.xlsx, .xls)만 지원합니다: {filename}")


@router.post("/upload")
async def upload_merge(files: List[UploadFile] = File(...)):
    if not files:
        raise HTTPException(400, "합칠 파일을 1개 이상 업로드하세요.")

    file_data = []
    for f in files:
        _check_ext(f.filename)
        content = await f.read()
        file_data.append((f.filename, content))

    try:
        result = merge_settlement_files(file_data)
    except ValueError as e:
        raise HTTPException(400, str(e))
    except Exception as e:
        raise HTTPException(400, f"병합 실패: {e}")

    merge_id = str(uuid.uuid4())
    _merge_cache[merge_id] = result

    return {
        "merge_id": merge_id,
        "per_file": result["per_file"],
        "total_rows": result["total_rows"],
        "columns": result["columns"],
    }


@router.get("/download/{merge_id}")
async def download_merge(merge_id: str):
    result = _merge_cache.get(merge_id)
    if not result:
        raise HTTPException(404, "병합 결과를 찾을 수 없습니다. 다시 업로드해주세요.")

    filename = result["filename"]
    return StreamingResponse(
        BytesIO(result["content"]),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(filename)}"},
    )
