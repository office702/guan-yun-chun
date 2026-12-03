"""Store pending Excel uploads and small preview responses."""

from alembic import op
import sqlalchemy as sa


revision = "024_excel_background_import"
down_revision = "023_excel_batch_oss_fields"
branch_labels = None
depends_on = None


def upgrade() -> None:
    op.add_column("excel_import_batches", sa.Column("preview_summary", sa.JSON(), nullable=True))
    op.add_column("excel_import_batches", sa.Column("upload_content", sa.LargeBinary(), nullable=True))


def downgrade() -> None:
    op.drop_column("excel_import_batches", "upload_content")
    op.drop_column("excel_import_batches", "preview_summary")
