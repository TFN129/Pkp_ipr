from django.db import migrations, models


def fill_sort_key(apps, schema_editor):
    """Заполняет sort_key для существующих HierarchyNode на основе code."""
    HierarchyNode = apps.get_model('core', 'HierarchyNode')
    for node in HierarchyNode.objects.all().iterator():
        if node.code:
            node.sort_key = '.'.join(p.zfill(4) for p in node.code.split('.'))
            node.save(update_fields=['sort_key'])


def clear_sort_key(apps, schema_editor):
    """Обратная операция — очищает sort_key."""
    HierarchyNode = apps.get_model('core', 'HierarchyNode')
    HierarchyNode.objects.update(sort_key='')


class Migration(migrations.Migration):

    dependencies = [
        ('core', '0031_hierarchynode_short_name'),   # <-- ЗАМЕНИ на реальный номер предыдущей миграции (тот, что был в исходном файле)
    ]

    operations = [
        migrations.AlterModelOptions(
            name='hierarchynode',
            options={'ordering': ['sort_key'], 'verbose_name': 'Узел иерархии ИПР', 'verbose_name_plural': 'Иерархия ИПР'},
        ),
        migrations.RemoveField(
            model_name='hierarchynode',
            name='order',
        ),
        migrations.AddField(
            model_name='hierarchynode',
            name='sort_key',
            field=models.CharField(blank=True, default='', editable=False, max_length=100, verbose_name='Ключ сортировки'),
        ),
        # НОВОЕ: заполняем sort_key для существующих записей
        migrations.RunPython(fill_sort_key, clear_sort_key),
    ]