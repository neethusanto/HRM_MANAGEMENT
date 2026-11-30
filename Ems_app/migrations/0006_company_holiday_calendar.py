from datetime import date

from django.db import migrations, models


HOLIDAYS_2026 = [
    (date(2026, 1, 26), 'Republic Day'),
    (date(2026, 3, 20), 'Id ul Fitr'),
    (date(2026, 4, 3), 'Good Friday'),
    (date(2026, 4, 11), 'Optional Leave'),
    (date(2026, 4, 15), 'Vishu'),
    (date(2026, 5, 27), 'Bakrid / Eid al-Adha'),
    (date(2026, 8, 15), 'Independence Day'),
    (date(2026, 8, 25), 'Onam'),
    (date(2026, 8, 26), 'Onam'),
    (date(2026, 8, 27), 'Onam'),
    (date(2026, 10, 2), 'Gandhi Jayanthi'),
    (date(2026, 10, 21), 'Navami'),
    (date(2026, 12, 25), 'Christmas'),
    (date(2026, 12, 26), 'Optional Leave'),
]


def seed_holidays(apps, schema_editor):
    CompanyHoliday = apps.get_model('Ems_app', 'CompanyHoliday')
    CompanyHoliday.objects.using(schema_editor.connection.alias).bulk_create([
        CompanyHoliday(date=day, year=day.year, name=name)
        for day, name in HOLIDAYS_2026
    ])


class Migration(migrations.Migration):
    dependencies = [
        ('Ems_app', '0005_attendance_multiple_daily_sessions'),
    ]

    operations = [
        migrations.CreateModel(
            name='CompanyHoliday',
            fields=[
                ('id', models.AutoField(auto_created=True, primary_key=True, serialize=False, verbose_name='ID')),
                ('date', models.DateField(unique=True)),
                ('name', models.CharField(max_length=120)),
                ('year', models.PositiveSmallIntegerField(db_index=True)),
            ],
            options={
                'db_table': 'company_holiday',
                'ordering': ['date'],
            },
        ),
        migrations.RunPython(seed_holidays, migrations.RunPython.noop),
    ]
