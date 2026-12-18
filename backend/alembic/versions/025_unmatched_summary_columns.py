"""Keep charged_at/total_amount of pending Excel rows outside raw_data.

The pending-match list only needs these two values, and extracting them from
the large raw_data JSON of every row made the list take seconds.
"""

from alembic import op
import sqlalchemy as sa


revision = "025_unmatched_summary_columns"
down_revision = "024_excel_background_import"
branch_labels = None
depends_on = None


def upgrade() -> None:
    op.add_column("excel_import_unmatched_records", sa.Column("summary_charged_at", sa.String(length=64), nullable=True))
    op.add_column("excel_import_unmatched_records", sa.Column("summary_total_amount", sa.String(length=64), nullable=True))
    op.execute(
        """
        UPDATE excel_import_unmatched_records
        SET summary_charged_at = COALESCE(raw_data -> 'normalized' ->> 'charged_at', raw_data ->> 'charged_at'),
            summary_total_amount = COALESCE(raw_data -> 'normalized' ->> 'total_amount', raw_data ->> 'total_amount')
        """
    )


def downgrade() -> None:
    op.drop_column("excel_import_unmatched_records", "summary_total_amount")
    op.drop_column("excel_import_unmatched_records", "summary_charged_at")
