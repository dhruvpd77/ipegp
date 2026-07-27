# Generated manually — column may already exist on some DBs from a prior partial change.

from django.db import migrations, models


def _ensure_college_name_column(apps, schema_editor):
    """Add college_name if missing; ensure empty string default for NOT NULL DBs."""
    connection = schema_editor.connection
    table = 'portal_faculty'
    with connection.cursor() as cursor:
        if connection.vendor == 'sqlite':
            cursor.execute(f'PRAGMA table_info({table})')
            cols = {row[1] for row in cursor.fetchall()}
            if 'college_name' not in cols:
                cursor.execute(
                    f'ALTER TABLE {table} ADD COLUMN college_name varchar(300) NOT NULL DEFAULT \'\''
                )
            else:
                cursor.execute(
                    f"UPDATE {table} SET college_name = '' WHERE college_name IS NULL"
                )
        else:
            # MySQL / others (e.g. PythonAnywhere)
            cursor.execute(f'SHOW COLUMNS FROM {table} LIKE %s', ['college_name'])
            if not cursor.fetchone():
                cursor.execute(
                    f'ALTER TABLE {table} ADD COLUMN college_name varchar(300) NOT NULL DEFAULT \'\''
                )
            else:
                cursor.execute(
                    f"UPDATE {table} SET college_name = '' WHERE college_name IS NULL"
                )


def _noop_reverse(apps, schema_editor):
    pass


class Migration(migrations.Migration):

    dependencies = [
        ('portal', '0023_external_submission_profile_updated'),
    ]

    operations = [
        migrations.SeparateDatabaseAndState(
            state_operations=[
                migrations.AddField(
                    model_name='faculty',
                    name='college_name',
                    field=models.CharField(
                        blank=True,
                        default='',
                        help_text='College / organization (mainly for external examiners).',
                        max_length=300,
                    ),
                ),
            ],
            database_operations=[
                migrations.RunPython(_ensure_college_name_column, _noop_reverse),
            ],
        ),
    ]
