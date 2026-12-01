from django.db import migrations

def set_status_defaults(apps, schema_editor):
    Status = apps.get_model('core', 'Status')
    
    # Для всех статусов по умолчанию ставим True (разрешаем перегенерацию)
    Status.objects.filter(entity_type='версия ИПР').update(regenerate_forms=True)
    
    # Для статуса "утверждено" ставим False (запрещаем)
    Status.objects.filter(
        entity_type='версия ИПР', 
        name__icontains='утверждено'
    ).update(regenerate_forms=False)

class Migration(migrations.Migration):

    dependencies = [
        # Здесь должен быть номер вашей предыдущей миграции (0011_...)
        ('core', '0011_alter_regform_by_year_inside_alter_regform_form_year'),
    ]

    operations = [
        migrations.RunPython(set_status_defaults),
    ]