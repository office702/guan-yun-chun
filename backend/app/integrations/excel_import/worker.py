from __future__ import annotations

import logging
from threading import Event
from time import monotonic

from sqlalchemy import select, text
from sqlalchemy.orm import Session

from ...core.config import settings
from ...db.session import SessionLocal
from ...models import ExcelImportBatch
from ..oss import OssStorageError, upload_excel_to_oss
from .parser import ExcelParseError
from .service import confirm_import, prepare_preview

logger = logging.getLogger(__name__)
PREVIEW_PENDING = "preview_pending"
CONFIRM_PENDING = "confirm_pending"
PENDING_STATUSES = (PREVIEW_PENDING, CONFIRM_PENDING)


def process_next_excel_import(db: Session) -> bool:
    # Serialize Excel imports across API replicas. PostgreSQL releases the lock
    # and rolls back in-flight changes if the worker process exits.
    if db.get_bind().dialect.name == "postgresql" and not db.scalar(
        text("SELECT pg_try_advisory_xact_lock(1932574001, 1)")
    ):
        return False
    batch = db.scalar(
        select(ExcelImportBatch)
        .where(ExcelImportBatch.status.in_(PENDING_STATUSES))
        .order_by(ExcelImportBatch.id)
        .limit(1)
        .with_for_update(skip_locked=True)
    )
    if batch is None:
        return False

    stage = batch.status
    started = monotonic()
    if stage == PREVIEW_PENDING:
        _process_preview(db, batch)
    else:
        try:
            with db.begin_nested():
                confirm_import(db, batch, batch.confirmed_by_id)
        except Exception:
            logger.exception("Excel batch %s confirmation failed", batch.id)
            batch.status = "preview"
            batch.confirmed_by_id = None
            batch.error_message = "确认导入失败，请重试"
    logger.info("Excel batch %s %s finished as %s in %.2fs", batch.id, stage, batch.status, monotonic() - started)
    return True


def _process_preview(db: Session, batch: ExcelImportBatch) -> None:
    content = batch.upload_content
    try:
        if not content:
            raise ExcelParseError("上传文件为空")
        started = monotonic()
        archive = upload_excel_to_oss(content, batch.file_name, uploaded_at=batch.uploaded_at)
        logger.info("Excel batch %s archive step took %.2fs", batch.id, monotonic() - started)
        if archive:
            batch.oss_bucket = archive.bucket
            batch.oss_object_key = archive.object_key
        with db.begin_nested():
            prepare_preview(db, batch, content, settings.excel_max_rows)
    except (ExcelParseError, OssStorageError) as exc:
        batch.status = "failed"
        batch.error_message = str(exc)
    except Exception:
        logger.exception("Excel batch %s preview failed", batch.id)
        batch.status = "failed"
        batch.error_message = "生成 Excel 预览失败，请重新上传"
    batch.upload_content = None


def run_excel_import_worker(stop: Event) -> None:
    while not stop.is_set():
        try:
            with SessionLocal.begin() as db:
                processed = process_next_excel_import(db)
            if processed:
                continue
        except Exception:
            logger.exception("Excel import worker failed to process the queue")
        stop.wait(1)
