from django.db import migrations


class Migration(migrations.Migration):

    dependencies = [
        ('Ems_app', '0004_add_october_team_attendance'),
    ]

    operations = [
        migrations.AlterUniqueTogether(
            name='attendance',
            unique_together=set(),
        ),
    ]
