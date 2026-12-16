from django import template
from django.urls import reverse

register = template.Library()

# Реестр вкладок карточки ИПР.
# Чтобы добавить новую вкладку — добавь строку сюда, создай view+шаблон,
# и в шаблоне используй {% ipr_tabs active='код' obj=obj %}.
IPR_TABS = [
    {'code': 'main',   'title': 'Основные данные',        'icon': 'bi-file-earmark-text', 'url': 'ipr_detail'},
    {'code': 'upload', 'title': 'Регламентные формы',     'icon': 'bi-cloud-arrow-up',    'url': 'ipr_upload_list'},
    {'code': 'tech',   'title': 'Техническая информация', 'icon': 'bi-info-circle',       'url': 'ipr_tech_info'},
]


@register.inclusion_tag('core/_ipr_tabs.html')
def ipr_tabs(active='main', obj=None):
    """
    Панель вкладок карточки ИПР + стрелка «К списку версий» + общий бейдж фоновых задач.
    active — код активной вкладки ('main', 'upload', 'tech');
    obj — объект IPRVersion. Если None (создание новой ИПР) — панель не рисуется.
    """
    if not obj:
        return {'tabs': [], 'has_active_processes': False}

    from core.models import UploadedForm  # локальный импорт, чтобы избежать циклов

    has_active_processes = (
        obj.is_reconciling or
        obj.is_processing_projects or
        obj.is_clearing or
        obj.is_deleting or
        UploadedForm.objects.filter(
            ipr_version=obj,
            status__in=['loading', 'creating_projects', 'deleting']
        ).exists()
    )

    tabs = []
    for t in IPR_TABS:
        tabs.append({
            'code': t['code'],
            'title': t['title'],
            'icon': t['icon'],
            'url': reverse(t['url'], kwargs={'pk': obj.pk}),
            'active': t['code'] == active,
        })
    return {'tabs': tabs, 'has_active_processes': has_active_processes}