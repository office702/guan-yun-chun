from __future__ import annotations

from fastapi import APIRouter, Depends, File, HTTPException, Query, Response, UploadFile
from sqlalchemy import desc, or_, select, update
from sqlalchemy.orm import Session, selectinload

from ...core.config import settings
from ...db.session import get_db
from ...integrations.excel_import.service import (
    bind_unmatched,
    ignore_unmatched_group,
    serialize_batch,
    serialize_unmatched_groups,
    summarize_unmatched_groups,
    unmatched_group_transactions,
)
from ...integrations.excel_import.worker import CONFIRM_PENDING, PENDING_STATUSES, PREVIEW_PENDING
from ...integrations.oss import (
    OssStorageError,
    compute_sha256,
    generate_excel_download_url,
)
from ...models import Customer, ExcelImportBatch, ExcelImportUnmatchedRecord, User
from ...schemas import ExcelImportBindRequest, ExcelImportIgnoreRequest
from ...services.query_scopes import formal_customer_condition
from ..deps import require_admin

router = APIRouter(prefix="/excel-imports", tags=["ABC Excel 导入"])


@router.post("/abc/preview", status_code=202)
def preview_abc_excel(
    upload: UploadFile = File(...),
    db: Session = Depends(get_db),
    operator: User = Depends(require_admin),
):
    file_name = upload.filename or "abc.xlsx"
    if not file_name.lower().endswith((".xlsx", ".xls")):
        raise HTTPException(status_code=400, detail="只支持 .xlsx 或 .xls 文件")
    if len(file_name) > 255:
        raise HTTPException(status_code=400, detail="Excel 文件名过长")
    max_bytes = settings.excel_max_file_size_mb * 1024 * 1024
    if upload.size is not None and upload.size > max_bytes:
        raise HTTPException(status_code=413, detail=f"文件过大，不能超过 {settings.excel_max_file_size_mb}MB")
    content = upload.file.read(max_bytes + 1)
    if len(content) > max_bytes:
        raise HTTPException(status_code=413, detail=f"文件过大，不能超过 {settings.excel_max_file_size_mb}MB")
    if not content:
        raise HTTPException(status_code=400, detail="上传文件为空")

    batch = ExcelImportBatch(
        file_name=file_name,
        uploaded_by_id=operator.id,
        file_sha256=compute_sha256(content),
        file_size_bytes=len(content),
        status=PREVIEW_PENDING,
        upload_content=content,
    )
    db.add(batch)
    db.flush()
    result = serialize_batch(batch)
    db.commit()
    return result


@router.post("/abc/{batch_id}/confirm", status_code=202)
def confirm_abc_excel(batch_id: int, response: Response, db: Session = Depends(get_db), operator: User = Depends(require_admin)):
    batch = db.get(ExcelImportBatch, batch_id)
    if not batch:
        raise HTTPException(status_code=404, detail="导入批次不存在")
    if batch.status == "preview":
        db.execute(
            update(ExcelImportBatch)
            .where(ExcelImportBatch.id == batch_id, ExcelImportBatch.status == "preview")
            .values(status=CONFIRM_PENDING, confirmed_by_id=operator.id, error_message=None)
        )
        db.refresh(batch)
    if batch.status == CONFIRM_PENDING:
        result = serialize_batch(batch)
        db.commit()
        return result
    if batch.confirmed_at is not None:
        response.status_code = 200
        return serialize_batch(batch)
    raise HTTPException(status_code=409, detail="该 Excel 批次尚未完成预览，无法确认导入")


@router.get("/abc/history")
def import_history(
    limit: int = Query(50, ge=1, le=200),
    db: Session = Depends(get_db),
    operator: User = Depends(require_admin),
):
    batches = db.scalars(select(ExcelImportBatch).order_by(desc(ExcelImportBatch.uploaded_at)).limit(limit)).all()
    return [serialize_batch(batch) for batch in batches]


@router.get("/abc/unmatched")
def unmatched_records(
    status: str | None = Query(None, pattern="^(pending|conflict)$"),
    batch_id: int | None = None,
    db: Session = Depends(get_db),
    operator: User = Depends(require_admin),
):
    query = select(ExcelImportUnmatchedRecord).options(selectinload(ExcelImportUnmatchedRecord.batch)).order_by(desc(ExcelImportUnmatchedRecord.created_at))
    if status:
        query = query.where(ExcelImportUnmatchedRecord.status == status)
    else:
        query = query.where(ExcelImportUnmatchedRecord.status.in_(["pending", "conflict"]))
    query = query.where(
        or_(
            ExcelImportUnmatchedRecord.customer_id.is_(None),
            ~ExcelImportUnmatchedRecord.customer_id.in_(
                select(Customer.id).where(formal_customer_condition())
            ),
        )
    )
    if batch_id:
        query = query.where(ExcelImportUnmatchedRecord.batch_id == batch_id)
    records = db.scalars(query.limit(2000)).all()
    return serialize_unmatched_groups(records)


def _pending_unmatched_conditions(status: str | None = None) -> list:
    """Open queue rows that do not already point at a formal customer."""
    return [
        ExcelImportUnmatchedRecord.status == status if status else ExcelImportUnmatchedRecord.status.in_(["pending", "conflict"]),
        or_(
            ExcelImportUnmatchedRecord.customer_id.is_(None),
            ~ExcelImportUnmatchedRecord.customer_id.in_(select(Customer.id).where(formal_customer_condition())),
        ),
    ]


@router.get("/abc/unmatched/customers")
def unmatched_customer_page(
    page: int = Query(1, ge=1),
    page_size: int = Query(50, ge=1, le=200),
    search: str | None = Query(None, max_length=100),
    status: str | None = Query(None, pattern="^(pending|conflict)$"),
    db: Session = Depends(get_db),
    operator: User = Depends(require_admin),
):
    """Paged customer-level summaries of the whole pending queue; transactions load per customer."""
    groups = summarize_unmatched_groups(db, _pending_unmatched_conditions(status))
    summary = {"customers": len(groups), "transactions": sum(group["transaction_count"] for group in groups)}
    needle = (search or "").strip().casefold()
    if needle:
        groups = [
            group for group in groups
            if any(needle in str(group.get(field) or "").casefold() for field in ("name", "phone", "external_customer_id"))
        ]
    start = (page - 1) * page_size
    return {"items": groups[start:start + page_size], "total": len(groups), "page": page, "page_size": page_size, "summary": summary}


@router.get("/abc/unmatched/customers/{record_id}/transactions")
def unmatched_customer_transactions(record_id: int, db: Session = Depends(get_db), operator: User = Depends(require_admin)):
    group = unmatched_group_transactions(db, _pending_unmatched_conditions(), record_id)
    if group is None:
        raise HTTPException(status_code=404, detail="待匹配记录不存在或已处理")
    return group


@router.post("/abc/unmatched/{record_id}/bind")
def bind_excel_record(record_id: int, payload: ExcelImportBindRequest, db: Session = Depends(get_db), operator: User = Depends(require_admin)):
    record = db.scalar(select(ExcelImportUnmatchedRecord).options(selectinload(ExcelImportUnmatchedRecord.batch)).where(ExcelImportUnmatchedRecord.id == record_id))
    customer = db.scalar(select(Customer).where(Customer.id == payload.customer_id, Customer.is_deleted.is_(False)))
    if not record:
        raise HTTPException(status_code=404, detail="待匹配记录不存在")
    if not customer:
        raise HTTPException(status_code=404, detail="目标客户不存在")
    if customer.lead_status in {"pending", "rejected"}:
        raise HTTPException(status_code=409, detail="只能绑定到审核完成的正式客户")
    try:
        action = bind_unmatched(db, record, customer, operator.id, payload.note)
        db.commit()
    except ValueError as exc:
        db.rollback()
        raise HTTPException(status_code=409, detail=str(exc)) from exc
    except Exception:
        db.rollback()
        raise
    return {"message": "Excel 记录已绑定并导入", "record_id": record_id, "customer_id": customer.id, "order_action": action}


@router.post("/abc/unmatched/{record_id}/ignore")
def ignore_excel_record(record_id: int, payload: ExcelImportIgnoreRequest, db: Session = Depends(get_db), operator: User = Depends(require_admin)):
    record = db.get(ExcelImportUnmatchedRecord, record_id)
    if not record:
        raise HTTPException(status_code=404, detail="待匹配记录不存在")
    try:
        ignore_unmatched_group(db, record, operator.id, payload.note)
        db.commit()
    except ValueError as exc:
        db.rollback()
        raise HTTPException(status_code=409, detail=str(exc)) from exc
    return {"message": "Excel 记录已忽略", "record_id": record_id, "status": record.status}


@router.get("/abc/{batch_id}/download")
def download_import_excel(batch_id: int, db: Session = Depends(get_db), operator: User = Depends(require_admin)):
    batch = db.get(ExcelImportBatch, batch_id)
    if not batch:
        raise HTTPException(status_code=404, detail="导入批次不存在")
    if not batch.oss_object_key:
        raise HTTPException(status_code=404, detail="该导入批次未归档原始文件")
    try:
        download_url = generate_excel_download_url(
            batch.oss_object_key,
            batch.file_name,
            bucket_name=batch.oss_bucket,
        )
    except OssStorageError as exc:
        raise HTTPException(status_code=503, detail=str(exc)) from exc
    return {
        "batch_id": batch.id,
        "file_name": batch.file_name,
        "download_url": download_url,
        "expires_in": settings.oss_url_expire_seconds,
    }


@router.get("/abc/{batch_id}")
def get_import_batch(batch_id: int, db: Session = Depends(get_db), operator: User = Depends(require_admin)):
    batch = db.get(ExcelImportBatch, batch_id)
    if not batch:
        raise HTTPException(status_code=404, detail="导入批次不存在")
    return serialize_batch(batch, include_preview=batch.status not in PENDING_STATUSES)
