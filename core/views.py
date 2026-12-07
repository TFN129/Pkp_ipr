import os
import threading
import time
import openpyxl
import json
import urllib.parse

from io import BytesIO
from urllib.parse import quote

from django.db import connections
from django.shortcuts import render, redirect, get_object_or_404
from django.contrib import messages
from django.db.models import Q, Max
from django.http import HttpResponse
from datetime import datetime

from django.db.models.functions import Cast
from django.db.models import FloatField

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.cell import WriteOnlyCell

from django.db import connection
from django.core.paginator import Paginator

from .models import (
    TSO, SubjectRF, Status, RegForm, HierarchyNode,
    IPRVersion, Project, ProjectVersion,
    UploadedForm, UploadedFormRawData,
    InterpretedData, UnifiedProjectData,  # <--- Добавили эти три
    ProjectFormLink, ReconciliationResult
)

from .forms import IPRVersionForm, ProjectVersionForm

# ---------- Справочники ----------

def home(request):
    ctx = {
        'tso_count': TSO.objects.count(),
        'subject_count': SubjectRF.objects.count(),
        'status_count': Status.objects.count(),
        'form_count': RegForm.objects.count(),
        'hier_count': HierarchyNode.objects.count(),
        'ipr_count': IPRVersion.objects.count(),
    }
    return render(request, 'core/home.html', ctx)


def tso_list(request):
    return render(request, 'core/tso_list.html', {'items': TSO.objects.all()})


def subject_list(request):
    return render(request, 'core/subject_list.html', {'items': SubjectRF.objects.all()})


# ---------- Версии ИПР ----------

IPR_SORT_FIELDS = {
    'code': 'code', 'tso': 'tso__short_name', 'subject': 'subject_rf__code',
    'period': 'year_start', 'year': 'year_disclosure', 'version': 'version_number',
    'approved': 'is_approved', 'status': 'status__name',
    'planned': 'planned_check_date', 'actual': 'actual_check_date',
    'published': 'publication_date', 'created': 'created_at', 'updated': 'updated_at',
}


def _apply_ipr_filters(qs, request):
    q = request.GET.get('q', '').strip()
    if q:
        qs = qs.filter(
            Q(code__icontains=q) |
            Q(tso__short_name__icontains=q) |
            Q(tso__full_name__icontains=q) |
            Q(subject_rf__name__icontains=q)
        )
    if request.GET.get('tso'):
        qs = qs.filter(tso_id=request.GET['tso'])
    if request.GET.get('status'):
        qs = qs.filter(status_id=request.GET['status'])
    if request.GET.get('year'):
        qs = qs.filter(year_disclosure=request.GET['year'])
    approved = request.GET.get('approved', '')
    if approved == '1':
        qs = qs.filter(is_approved=True)
    elif approved == '0':
        qs = qs.filter(is_approved=False)
    return qs


def _apply_ipr_sort(qs, request):
    sort_key = request.GET.get('sort', 'year')
    sort_field = IPR_SORT_FIELDS.get(sort_key, 'year_disclosure')
    sort_dir = request.GET.get('dir', 'desc')
    return qs.order_by(('' if sort_dir == 'asc' else '-') + sort_field), sort_key, sort_dir


def ipr_list(request):
    qs = IPRVersion.objects.select_related('tso', 'subject_rf', 'status')
    qs = _apply_ipr_filters(qs, request)
    qs, sort_key, sort_dir = _apply_ipr_sort(qs, request)

    ctx = {
        'items': qs,
        'tso_options': TSO.objects.all(),
        'status_options': Status.objects.filter(entity_type='версия ИПР'),
        'year_options': IPRVersion.objects.values_list('year_disclosure', flat=True)
                            .distinct().order_by('-year_disclosure'),
        'filter_q': request.GET.get('q', ''),
        'filter_tso': request.GET.get('tso', ''),
        'filter_status': request.GET.get('status', ''),
        'filter_year': str(request.GET.get('year', '')),
        'filter_approved': request.GET.get('approved', ''),
        'sort_key': sort_key, 'sort_dir': sort_dir,
    }
    return render(request, 'core/ipr_list.html', ctx)


IPR_EXPORT_COLUMNS = {
    'code': ('Код ИПР', lambda v: v.code),
    'tso': ('ТСО', lambda v: v.tso.short_name),
    'subject': ('Субъект РФ', lambda v: v.subject_rf.name),
    'period': ('Период', lambda v: f"{v.year_start}–{v.year_end}"),
    'year': ('Год раскрытия', lambda v: v.year_disclosure),
    'version': ('Версия', lambda v: v.version_number),
    'approved': ('Утверждённая', lambda v: 'Да' if v.is_approved else 'Нет'),
    'order': ('Приказ',
              lambda v: f"№ {v.order_number} от {v.order_date.strftime('%d.%m.%Y')}"
                        if v.order_number and v.order_date else '—'),
    'status': ('Статус', lambda v: v.status.name if v.status else '—'),
    'planned': ('Плановая проверка',
                lambda v: v.planned_check_date.strftime('%d.%m.%Y')
                          if v.planned_check_date else '—'),
    'actual': ('Фактическая проверка',
               lambda v: v.actual_check_date.strftime('%d.%m.%Y')
                         if v.actual_check_date else '—'),
    'published': ('Дата публикации',
                  lambda v: v.publication_date.strftime('%d.%m.%Y')
                            if v.publication_date else '—'),
    'created': ('Создана', lambda v: v.created_at.strftime('%d.%m.%Y %H:%M')),
    'updated': ('Изменена', lambda v: v.updated_at.strftime('%d.%m.%Y %H:%M')),
    'actions': ('Действия', lambda v: ''),
}


def ipr_export(request):
    qs = IPRVersion.objects.select_related('tso', 'subject_rf', 'status')
    qs = _apply_ipr_filters(qs, request)
    qs, _, _ = _apply_ipr_sort(qs, request)

    cols_param = request.GET.get('cols', '')
    if cols_param:
        cols = [c for c in cols_param.split(',') if c in IPR_EXPORT_COLUMNS]
    else:
        cols = [c for c in IPR_EXPORT_COLUMNS if c != 'actions']

    wb = Workbook()
    ws = wb.active
    ws.title = 'Версии ИПР'

    header_font = Font(bold=True)
    header_fill = PatternFill('solid', fgColor='D9E1F2')
    for col_idx, col_key in enumerate(cols, start=1):
        cell = ws.cell(row=1, column=col_idx, value=IPR_EXPORT_COLUMNS[col_key][0])
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    for row_idx, obj in enumerate(qs, start=2):
        for col_idx, col_key in enumerate(cols, start=1):
            ws.cell(row=row_idx, column=col_idx, value=IPR_EXPORT_COLUMNS[col_key][1](obj))

    for col_idx, _ in enumerate(cols, start=1):
        ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = 22
    ws.freeze_panes = 'A2'
    ws.row_dimensions[1].height = 30

    # ДЕЛАЕМ ЕДИНЫЙ ФОРМАТ ДЛЯ ВЕРСИЙ ИПР
    safe_title = "Версии ИПР"
    timestamp = datetime.now().strftime('%Y%m%d-%H%M%S')
    filename = f"{safe_title}_{timestamp}.xlsx"

    response = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    
    encoded_filename = quote(filename)
    response['Content-Disposition'] = f"attachment; filename*=UTF-8''{encoded_filename}"
    
    wb.save(response)
    return response


def ipr_create(request):
    if request.method == 'POST':
        form = IPRVersionForm(request.POST)
        if form.is_valid():
            obj = form.save()
            messages.success(request, f'Создана версия ИПР: {obj.code}')
            return redirect('ipr_detail', pk=obj.pk)
    else:
        form = IPRVersionForm()
    return render(request, 'core/ipr_form.html', {
        'form': form, 'title': 'Новая версия ИПР', 'is_edit': False,
    })

def ipr_detail(request, pk):
    """Открытие карточки в режиме ПРОСМОТРА (только чтение)."""
    obj = get_object_or_404(IPRVersion, pk=pk)
    form = IPRVersionForm(instance=obj)
    
    # Делаем все поля формы неактивными (серыми)
    for field in form.fields.values():
        field.disabled = True 
        
    return render(request, 'core/ipr_form.html', {
        'form': form, 
        'title': f'Просмотр ИПР: {obj.code}', 
        'obj': obj, 
        'is_edit': False, 
        'is_readonly': True
    })


def ipr_edit(request, pk):
    """Открытие карточки в режиме РЕДАКТИРОВАНИЯ."""
    obj = get_object_or_404(IPRVersion, pk=pk)
    
    # Проверяем, пришли ли мы сюда после копирования (в URL или в самой форме)
    is_copy = request.GET.get('is_copy') == '1' or request.POST.get('is_copy') == '1'

    if request.method == 'POST':
        form = IPRVersionForm(request.POST, instance=obj, is_copy=is_copy)
        if form.is_valid():
            obj = form.save()
            messages.success(request, f'Версия ИПР сохранена: {obj.code}')
            
            # Читаем, какую кнопку нажал пользователь
            action = request.POST.get('action')
            if action == 'save_and_exit':
                return redirect('ipr_list') # Кнопка "Сохранить и выйти"
            
            # Если нажали просто "Сохранить", остаемся в карточке (перекидываем в режим просмотра)
            return redirect('ipr_detail', pk=obj.pk) 
        else:
            messages.error(request, 'Пожалуйста, исправьте ошибки в форме.')
    else:
        form = IPRVersionForm(instance=obj, is_copy=is_copy)
    
    return render(request, 'core/ipr_form.html', {
        'form': form, 
        'title': f'Редактирование: {obj.code}',
        'obj': obj, 
        'is_edit': True,
        'is_copy': is_copy,
        'is_readonly': False # Разрешаем редактирование
    })



def ipr_delete(request, pk):
    obj = get_object_or_404(IPRVersion, pk=pk)
    if request.method == 'POST':
        code = obj.code
        obj.delete()
        messages.success(request, f'Версия ИПР удалена: {code}')
        return redirect('ipr_list')
    return render(request, 'core/ipr_confirm_delete.html', {'obj': obj})


def ipr_copy(request, pk):
    src = get_object_or_404(IPRVersion, pk=pk)
    if request.method == 'POST':
        copy = IPRVersion(
            tso=src.tso, subject_rf=src.subject_rf,
            year_start=src.year_start, year_end=src.year_end,
            year_disclosure=src.year_disclosure,
            is_approved=False,
             # ВОТ ЗДЕСЬ МЫ УБРАЛИ comparison_approved и comparison_previous
            planned_check_date=src.planned_check_date,
            note=(src.note + '\n\n[Копия с версии ' + src.code + ']').strip(),
        )
        try:
            copy.status = Status.objects.get(entity_type='версия ИПР', code='1')
        except Status.DoesNotExist:
            pass
        copy.save()
        messages.success(request, f'Создана копия: {copy.code}')
        return redirect('ipr_edit', pk=copy.pk)
    return render(request, 'core/ipr_confirm_copy.html', {'obj': src})

from datetime import datetime

def parse_form_years(form_year_str, year_start, year_end, year_disclosure):
    """Вспомогательная функция: превращает строку 'ALL,-1' в список конкретных годов."""
    if not form_year_str or form_year_str.upper() == 'NO':
        return [None]
    
    years = set()
    parts = [p.strip() for p in form_year_str.split(',')]
    
    for p in parts:
        if p.upper() == 'ALL':
            years.update(range(year_start, year_end + 1))
        elif p.upper() == 'NO':
            return [None]
        else:
            try:
                offset = int(p)
                years.add(year_disclosure + offset)
            except ValueError:
                pass
                
    return sorted(list(years))

from django.db.models import Q # Убедитесь, что это есть в импортах сверху

def generate_forms_for_ipr(ipr_version):
    # Проверяем статус: нужно ли перегенерировать?
    if ipr_version.status and not ipr_version.status.regenerate_forms:
        return  

    # 1. Создаем/обновляем активные формы
    active_forms = RegForm.objects.filter(is_active=True)
    for reg_form in active_forms:
        form_years = parse_form_years(
            reg_form.form_year, ipr_version.year_start, ipr_version.year_end, ipr_version.year_disclosure
        )
        for f_year in form_years:
            UploadedForm.objects.get_or_create(
                ipr_version=ipr_version, reg_form=reg_form, form_year=f_year, 
                defaults={'status': 'pending', 'is_excluded': False}
            )
            
    # 2. ЖЕСТКАЯ ОЧИСТКА: Проходим по всем записям этой ИПР
    all_uploaded = UploadedForm.objects.filter(ipr_version=ipr_version)
    
    for uf in all_uploaded:
        # Если форма в справочнике стала НЕактивной
        if not uf.reg_form.is_active:
            # Если файл НЕ загружен - удаляем запись
            if not uf.file_name or str(uf.file_name).strip() == '':
                uf.delete()
            else:
                # Если файл загружен - помечаем как исключенную
                uf.is_excluded = True
                uf.save()
        else:
            # Если форма активна - снимаем флаг (на случай, если он был)
            if uf.is_excluded:
                uf.is_excluded = False
                uf.save()

def parse_form_years(form_year_str, year_start, year_end, year_disclosure):
    """Вспомогательная функция: превращает строку 'ALL,-1' в список конкретных годов."""
    if not form_year_str or form_year_str.upper() == 'NO':
        return [None]
    
    years = set()
    parts = [p.strip() for p in form_year_str.split(',')]
    
    for p in parts:
        if p.upper() == 'ALL':
            years.update(range(year_start, year_end + 1))
        elif p.upper() == 'NO':
            return [None]
        else:
            try:
                offset = int(p)
                years.add(year_disclosure + offset)
            except ValueError:
                pass
                
    return sorted(list(years))


UPLOAD_EXPORT_COLUMNS = {
    'form': ('Форма', lambda v: v.reg_form.name),
    'year': ('Год формы', lambda v: v.form_year or '-'),
    'type': ('Тип', lambda v: v.reg_form.get_form_type_display()),
    'projects': ('Проектов', lambda v: v.progress_total or 0),
    'rows': ('Строк', lambda v: v.raw_row_count or 0),
    'status': ('Статус', lambda v: v.get_status_display()),
    'excluded': ('Исключена', lambda v: 'Да' if v.is_excluded else 'Нет'),
}

UPLOAD_EXPORT_COLUMNS = {
    'form': ('Форма', lambda v: v.reg_form.name),
    'year': ('Год формы', lambda v: v.form_year or '-'),
    'type': ('Тип', lambda v: v.reg_form.get_form_type_display()),
    'projects': ('Проектов', lambda v: v.progress_total or 0),
    'rows': ('Строк', lambda v: v.raw_row_count or 0),
    'status': ('Статус', lambda v: v.get_status_display()),
    'excluded': ('Исключена', lambda v: 'Да' if v.is_excluded else 'Нет'),
}

def ipr_upload_list(request, pk):
    ipr = get_object_or_404(IPRVersion, pk=pk)
    generate_forms_for_ipr(ipr)
    
    from django.db.models.functions import Cast
    from django.db.models import FloatField, Q
    
    # Базовый запрос с числовой сортировкой
    qs = UploadedForm.objects.filter(ipr_version=ipr)\
        .select_related('reg_form')\
        .annotate(form_num_val=Cast('reg_form__form_number', output_field=FloatField()))

    # Фильтрация
    q = request.GET.get('q', '').strip()
    if q:
        qs = qs.filter(reg_form__name__icontains=q)
    
    status_filter = request.GET.get('status', '')
    if status_filter:
        qs = qs.filter(status=status_filter)
        
    type_filter = request.GET.get('form_type', '')
    if type_filter:
        qs = qs.filter(reg_form__form_type=type_filter)

    # Сортировка
    sort_key = request.GET.get('sort', 'form')
    sort_dir = request.GET.get('dir', 'asc')
    
    if sort_key == 'form':
        order = ('' if sort_dir == 'asc' else '-') + 'form_num_val'
    elif sort_key == 'year':
        order = ('' if sort_dir == 'asc' else '-') + 'form_year'
    elif sort_key == 'status':
        order = ('' if sort_dir == 'asc' else '-') + 'status'
    else:
        order = 'form_num_val'

    # Применяем сортировку и вторичный ключ (год формы)
    qs = qs.order_by(order, 'form_year')

    ctx = {
        'ipr': ipr,
        'forms': qs,
        'export_cols': UPLOAD_EXPORT_COLUMNS,
        'filter_q': q,
        'filter_status': status_filter,
        'filter_type': type_filter,
        'form_types': RegForm.FORM_TYPE_CHOICES,
        'sort_key': sort_key,
        'sort_dir': sort_dir,
    }
    
    # Проверяем, есть ли уже сохраненные результаты сверки для этой ИПР
    ctx['has_reconciliation_results'] = ReconciliationResult.objects.filter(ipr_version=ipr).exists()

    # ДОБАВЛЯЕМ ВОТ ЭТУ СТРОКУ:
    # Проверяем, есть ли формы в промежуточном статусе (загрузка, создание, удаление)
    ctx['has_active_processes'] = UploadedForm.objects.filter(
        ipr_version=ipr, 
        status__in=['loading', 'creating_projects', 'deleting']
    ).exists()

    return render(request, 'core/ipr_upload.html', ctx)

def ipr_upload_export(request, pk):
    """Экспорт перечня форм в Excel с учетом видимых колонок и фильтров."""
    ipr = get_object_or_404(IPRVersion, pk=pk)
    qs = UploadedForm.objects.filter(ipr_version=ipr).select_related('reg_form')
    
    # Применяем те же фильтры, что и в ipr_upload_list
    q = request.GET.get('q', '').strip()
    if q:
        qs = qs.filter(reg_form__name__icontains=q)
    status_filter = request.GET.get('status', '')
    if status_filter:
        qs = qs.filter(status=status_filter)
    type_filter = request.GET.get('form_type', '')
    if type_filter:
        qs = qs.filter(reg_form__form_type=type_filter)

    # Получаем колонки из JS (через параметр cols)
    cols_param = request.GET.get('cols', '')
    if cols_param:
        cols = [c for c in cols_param.split(',') if c in UPLOAD_EXPORT_COLUMNS]
    else:
        cols = list(UPLOAD_EXPORT_COLUMNS.keys())

    wb = Workbook()
    ws = wb.active
    ws.title = 'Регламентные формы'

    # Заголовки
    for col_idx, col_key in enumerate(cols, start=1):
        cell = ws.cell(row=1, column=col_idx, value=UPLOAD_EXPORT_COLUMNS[col_key][0])
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', fgColor='D9E1F2')
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    # Данные
    for row_idx, obj in enumerate(qs, start=2):
        for col_idx, col_key in enumerate(cols, start=1):
            ws.cell(row=row_idx, column=col_idx, value=UPLOAD_EXPORT_COLUMNS[col_key][1](obj))

    # Ширина
    for col_idx in range(1, len(cols) + 1):
        ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = 25
    ws.freeze_panes = 'A2'

    # НОВЫЙ ФОРМАТ ИМЕНИ ФАЙЛА
    safe_title = f"Регламентные формы {ipr.code}".replace(' ', '_').replace(':', '-').replace('(', '').replace(')', '')
    timestamp = datetime.now().strftime('%Y%m%d-%H%M%S')
    filename = f"{safe_title}_{timestamp}.xlsx"

    response = HttpResponse(content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    
    # КОДИРУЕМ ИМЯ ФАЙЛА ДЛЯ БРАУЗЕРА (чтобы кириллица не превращалась в "загруженное")
    encoded_filename = quote(filename)
    response['Content-Disposition'] = f"attachment; filename*=UTF-8''{encoded_filename}"
    
    wb.save(response)
    return response

# ---------- Версии проектов ----------

PROJECT_SORT_FIELDS = {
    'code': 'code', 'project_code': 'project__project_code',
    'name': 'name', 'hierarchy': 'hierarchy_node__order',
    'stage': 'stage', 'year_start': 'year_start', 'year_end': 'year_end',
    'created': 'created_at', 'updated': 'updated_at',
}


def _apply_project_filters(qs, request):
    q = request.GET.get('q', '').strip()
    if q:
        qs = qs.filter(
            Q(code__icontains=q) |
            Q(project__project_code__icontains=q) |
            Q(name__icontains=q)
        )
    if request.GET.get('node'):
        qs = qs.filter(hierarchy_node_id=request.GET['node'])
    if request.GET.get('stage'):
        qs = qs.filter(stage=request.GET['stage'])
    # Фильтр «только без узла» — для поиска проблем после импорта
    if request.GET.get('no_node') == '1':
        qs = qs.filter(hierarchy_node__isnull=True, hierarchy_code__gt='')
    return qs


def _apply_project_sort(qs, request):
    sort_key = request.GET.get('sort', 'code')
    sort_field = PROJECT_SORT_FIELDS.get(sort_key, 'code')
    sort_dir = request.GET.get('dir', 'asc')
    return qs.order_by(('' if sort_dir == 'asc' else '-') + sort_field), sort_key, sort_dir


def project_list(request, ipr_pk):
    ipr = get_object_or_404(IPRVersion, pk=ipr_pk)
    qs = ipr.project_versions.select_related('project', 'hierarchy_node')
    qs = _apply_project_filters(qs, request)
    qs, sort_key, sort_dir = _apply_project_sort(qs, request)

    ctx = {
        'ipr': ipr,
        'items': qs,
        'node_options': HierarchyNode.objects.order_by('order', 'code'),
        'stage_choices': ProjectVersion.STAGE_CHOICES,
        'filter_q': request.GET.get('q', ''),
        'filter_node': request.GET.get('node', ''),
        'filter_stage': request.GET.get('stage', ''),
        'filter_no_node': request.GET.get('no_node', ''),
        'sort_key': sort_key, 'sort_dir': sort_dir,
    }
    return render(request, 'core/project_list.html', ctx)


PROJECT_EXPORT_COLUMNS = {
    'code': ('Код версии', lambda p: p.code),
    'project_code': ('ID проекта', lambda p: p.project.project_code),
    'name': ('Наименование', lambda p: p.name),
    'hierarchy_code': ('Код узла (форма)', lambda p: p.hierarchy_code or '—'),
    'hierarchy': ('Узел иерархии (справ.)',
                  lambda p: f"{p.hierarchy_node.code} — {p.hierarchy_node.name}"
                            if p.hierarchy_node else '—'),
    'hierarchy_status': ('Статус узла', lambda p: {
        'ok': 'ОК', 'not_found': 'Не найден', 'wrong_level': 'Неверный уровень',
        'empty': '—',
    }.get(p.hierarchy_status, '—')),
    'stage': ('Стадия', lambda p: p.get_stage_display() if p.stage else '—'),
    'year_start': ('Год начала', lambda p: p.year_start or '—'),
    'year_end': ('Год окончания', lambda p: p.year_end or '—'),
    'created': ('Создан', lambda p: p.created_at.strftime('%d.%m.%Y %H:%M')),
    'updated': ('Изменён', lambda p: p.updated_at.strftime('%d.%m.%Y %H:%M')),
}


def project_export(request, ipr_pk):
    ipr = get_object_or_404(IPRVersion, pk=ipr_pk)
    qs = ipr.project_versions.select_related('project', 'hierarchy_node')
    qs = _apply_project_filters(qs, request)
    qs, _, _ = _apply_project_sort(qs, request)

    cols_param = request.GET.get('cols', '')
    if cols_param:
        cols = [c for c in cols_param.split(',') if c in PROJECT_EXPORT_COLUMNS]
    else:
        cols = list(PROJECT_EXPORT_COLUMNS.keys())

    wb = Workbook()
    ws = wb.active
    ws.title = 'Проекты ИПР'

    header_font = Font(bold=True)
    header_fill = PatternFill('solid', fgColor='D9E1F2')
    for col_idx, col_key in enumerate(cols, start=1):
        cell = ws.cell(row=1, column=col_idx, value=PROJECT_EXPORT_COLUMNS[col_key][0])
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    for row_idx, obj in enumerate(qs, start=2):
        for col_idx, col_key in enumerate(cols, start=1):
            ws.cell(row=row_idx, column=col_idx, value=PROJECT_EXPORT_COLUMNS[col_key][1](obj))

    for col_idx, _ in enumerate(cols, start=1):
        ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = 28
    ws.freeze_panes = 'A2'
    ws.row_dimensions[1].height = 30

    safe_code = ipr.code.replace(' ', '_').replace(':', '_').replace('(', '').replace(')', '')
    filename = f"projects_{safe_code}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    response = HttpResponse(
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )
    response['Content-Disposition'] = f'attachment; filename="{filename}"'
    wb.save(response)
    return response


def project_create(request, ipr_pk):
    ipr = get_object_or_404(IPRVersion, pk=ipr_pk)
    if request.method == 'POST':
        form = ProjectVersionForm(request.POST)
        if form.is_valid():
            project_code = form.cleaned_data['project_code'].strip()
            # Найти или создать мастер-проект
            project, _ = Project.objects.get_or_create(
                tso=ipr.tso, project_code=project_code,
            )
            pv = form.save(commit=False)
            pv.project = project
            pv.ipr_version = ipr
            try:
                pv.save()
                messages.success(request, f'Создана версия проекта: {pv.code}')
                return redirect('project_list', ipr_pk=ipr.pk)
            except Exception as e:
                messages.error(request, f'Ошибка сохранения: {e}')
        else:
            messages.error(request, 'Проверьте заполнение формы')
    else:
        form = ProjectVersionForm()
    return render(request, 'core/project_form.html', {
        'form': form, 'ipr': ipr, 'title': 'Новый проект', 'is_edit': False,
    })


def project_edit(request, ipr_pk, pk):
    ipr = get_object_or_404(IPRVersion, pk=ipr_pk)
    obj = get_object_or_404(ProjectVersion, pk=pk, ipr_version=ipr)
    if request.method == 'POST':
        form = ProjectVersionForm(request.POST, instance=obj)
        if form.is_valid():
            new_code = form.cleaned_data['project_code'].strip()
            # Если код изменился — ищем/создаём другой мастер-проект
            if new_code != obj.project.project_code:
                project, _ = Project.objects.get_or_create(
                    tso=ipr.tso, project_code=new_code,
                )
                obj.project = project
            obj = form.save(commit=False)
            obj.save()
            messages.success(request, f'Проект сохранён: {obj.code}')
            return redirect('project_list', ipr_pk=ipr.pk)
    else:
        form = ProjectVersionForm(instance=obj)
    return render(request, 'core/project_form.html', {
        'form': form, 'ipr': ipr, 'obj': obj,
        'title': f'Редактирование: {obj.code}', 'is_edit': True,
    })


def project_delete(request, ipr_pk, pk):
    ipr = get_object_or_404(IPRVersion, pk=ipr_pk)
    obj = get_object_or_404(ProjectVersion, pk=pk, ipr_version=ipr)
    if request.method == 'POST':
        code = obj.code
        obj.delete()
        messages.success(request, f'Проект удалён: {code}')
        return redirect('project_list', ipr_pk=ipr.pk)
    return render(request, 'core/project_confirm_delete.html', {'ipr': ipr, 'obj': obj})


from django.db import connections

def shutdown_app(request):
    """Безопасное завершение работы сервера."""
    
    def kill_server():
        time.sleep(1.5) 
        print("Завершение работы приложения...")
        # 1. Корректно закрываем соединения с БД
        connections.close_all()
        # 2. Завершаем процесс
        os._exit(0) 
        
    threading.Thread(target=kill_server, daemon=True).start()
    return render(request, 'core/shutdown.html')

def upload_form_file(request, ipr_pk, form_id, year):
    if request.method == 'POST' and request.FILES.get('file'):
        ipr = get_object_or_404(IPRVersion, pk=ipr_pk)
        form = get_object_or_404(RegForm, pk=form_id)
        file = request.FILES['file']
        
        # 1. Обрабатываем параметр года (если пришел '0' или пусто, значит год не задан)
        form_year_val = None if year in ['0', 'None', ''] else int(year)
        
        try:
            import openpyxl, re
            wb = openpyxl.load_workbook(file, data_only=True)
            sheet = wb.active
            raw_data = []
            for row in sheet.iter_rows(values_only=True):
                clean_row = [str(cell) if cell is not None else "" for cell in row]
                raw_data.append(clean_row)
            
            def clean_text(text):
                text = str(text).lower()
                text = re.sub(r'[«»"\'()]', '', text)
                text = re.sub(r'\s+', ' ', text)
                return text.strip()

            expected_tso = clean_text(ipr.tso.full_name)
            expected_form_name = clean_text(form.name) 
            found_tso = False
            found_year_disclosure = False
            found_form_name = False
            found_form_year = False if form_year_val else True # Если год формы не задан, проверка не нужна
            
            # Объединяем весь верх файла для проверок
            header_text = ""
            for check_row in raw_data[:30]:
                row_text = " ".join([str(c) for c in check_row if c])
                header_text += clean_text(row_text) + " "
            
            # Проверка 1: ТСО
            if "инвестиционная программа" in header_text and expected_tso in header_text:
                found_tso = True
                
            # Проверка 2: Год раскрытия ИПР
            match_disclosure = re.search(r'год\s+раскрытия\s+информации[:\s]*(\d{4})', header_text)
            if match_disclosure and match_disclosure.group(1) == str(ipr.year_disclosure):
                found_year_disclosure = True
                
            # Проверка 3: Название формы
            if expected_form_name.split('.')[0].strip() in header_text:
                found_form_name = True
                
            # Проверка 4: Год формы (если он задан)
            if form_year_val:
                match_form_year = re.search(r'на\s+(\d{4})\s+год', header_text)
                if match_form_year and match_form_year.group(1) == str(form_year_val):
                    found_form_year = True
            
            if not found_tso: raise ValueError("Название организации не совпадает с карточкой ИПР.")
            if not found_year_disclosure: raise ValueError(f"Не найден или не совпадает 'Год раскрытия информации: {ipr.year_disclosure}'.")
            if not found_form_name: raise ValueError(f"Не найдено название формы '{form.name}'.")
            if not found_form_year: raise ValueError(f"Не найден год формы 'на {form_year_val} год'.")
            
            # СЧИТЫВАЕМ ПРОЕКТЫ
            projects_count = 0
            header_idx = -1
            code_col = -1
            name_col = -1
            
            for i, row in enumerate(raw_data):
                row_str = [str(c).lower().strip() for c in row]
                if any('идентификатор' in c for c in row_str):
                    header_idx = i
                    for j, c in enumerate(row_str):
                        if 'идентификатор' in c: code_col = j
                        if 'наименование' in c and name_col == -1: name_col = j
                    break
                    
            if header_idx != -1 and code_col != -1:
                for row in raw_data[header_idx + 1:]:
                    if not row or len(row) <= code_col: continue
                    code = str(row[code_col]).strip()
                    name = str(row[name_col]).strip() if name_col != -1 else ""
                    if not code or code.lower() in ['нд', '', 'none', 'г']: continue
                    if len(row) >= 3 and str(row[0]).strip() == '1' and str(row[1]).strip() == '2' and str(row[2]).strip() == '3': continue
                    if code.isdigit() and name.isdigit(): continue
                    projects_count += 1

            # СОХРАНЯЕМ МЕТАДАННЫЕ (легкая таблица)
            form_obj, _ = UploadedForm.objects.update_or_create(
                ipr_version=ipr, 
                reg_form=form, 
                form_year=form_year_val,
                defaults={
                    'file_name': file.name, 
                    'status': 'success', 
                    'error_log': '',
                    'progress_total': projects_count, 
                    'raw_row_count': len(raw_data),
                    'is_excluded': False 
                }
            )
            
            # СОХРАНЯЕМ ТЯЖЕЛЫЕ ДАННЫЕ (отдельная таблица)
            UploadedFormRawData.objects.update_or_create(
                uploaded_form=form_obj,
                defaults={'data': raw_data}
            )            

            messages.success(request, f'Файл "{file.name}" загружен. Проверки пройдены. Найдено проектов: {projects_count}.')
            
        except Exception as e:
            messages.error(request, f'Ошибка загрузки: {e}')
            
    return redirect('ipr_upload_list', pk=ipr_pk)


def interpret_form(request, ipr_pk, upload_id):
    """Интерпретирует конкретный загруженный файл."""
    ipr = get_object_or_404(IPRVersion, pk=ipr_pk)
    upload = get_object_or_404(UploadedForm, pk=upload_id, ipr_version=ipr)
    
    if upload.status != 'success' or not upload.raw_data:
        messages.error(request, 'Файл не загружен или содержит ошибки чтения.')
        return redirect('ipr_upload_list', pk=ipr.pk)

    try:
        raw_data = upload.raw_data
        header_row_index = -1
        col_indices = {'code': -1, 'name': -1, 'stage': -1, 'year_start': -1, 'year_end': -1, 'hier': -1}
        
        # 1. Ищем строку с заголовками
        for i, row in enumerate(raw_data):
            row_str = [str(cell).lower().strip() for cell in row]
            if any('идентификатор' in cell for cell in row_str):
                header_row_index = i
                for j, cell in enumerate(row_str):
                    if 'идентификатор' in cell: col_indices['code'] = j
                    elif 'наименование' in cell and col_indices['name'] == -1: col_indices['name'] = j
                    elif 'стадия' in cell: col_indices['stage'] = j
                    elif 'год начала' in cell: col_indices['year_start'] = j
                    elif 'год окончания' in cell: col_indices['year_end'] = j
                    elif 'номер группы' in cell: col_indices['hier'] = j
                break
        
        if header_row_index == -1:
            raise ValueError("Не удалось найти строку с заголовками (идентификатор проекта).")

        projects_created = 0
        
        # 2. Проходим по строкам после заголовков
        for row in raw_data[header_row_index + 1:]:
            if not row or len(row) <= max(col_indices.values()):
                continue
            
            code = str(row[col_indices['code']]).strip()
            name = str(row[col_indices['name']]).strip()
            
            # Пропускаем пустые строки, итоговые строки и групповые строки (Г)
            if not code or code.lower() in ['нд', '', 'none', 'г']:
                continue
            
            # Исключаем строку нумерации столбцов (1, 2, 3...)
            if len(row) >= 3 and str(row[0]).strip() == '1' and str(row[1]).strip() == '2':
                continue

            # Парсим годы
            def parse_int(val):
                try: return int(float(val))
                except (ValueError, TypeError): return None
            
            year_start = parse_int(row[col_indices['year_start']]) if col_indices['year_start'] != -1 else None
            year_end = parse_int(row[col_indices['year_end']]) if col_indices['year_end'] != -1 else None
            stage = str(row[col_indices['stage']]).strip() if col_indices['stage'] != -1 else ''
            hier_code = str(row[col_indices['hier']]).strip() if col_indices['hier'] != -1 else ''

            # 3. Создаем или обновляем мастер-проект
            project, _ = Project.objects.get_or_create(
                tso=ipr.tso,
                subject_rf=ipr.subject_rf,
                project_code=code
            )

            # 4. Создаем или обновляем версию проекта
            pv, created = ProjectVersion.objects.get_or_create(
                project=project,
                ipr_version=ipr,
                defaults={
                    'name': name,
                    'stage': stage,
                    'year_start': year_start,
                    'year_end': year_end,
                    'hierarchy_code': hier_code
                }
            )
            if not created:
                pv.name = name
                pv.stage = stage
                pv.year_start = year_start
                pv.year_end = year_end
                pv.hierarchy_code = hier_code
                pv.save()
            
            projects_created += 1

        messages.success(request, f'Интерпретация завершена. Создано проектов: {projects_created}.')
        
    except Exception as e:
        upload.error_log = str(e)
        upload.save()
        messages.error(request, f'Ошибка интерпретации: {e}')

    return redirect('ipr_upload_list', pk=ipr.pk)

def create_projects_for_form(request, ipr_pk, upload_id):
    """Создает проекты и версии из загруженной формы с оптимизацией БД."""
    ipr = get_object_or_404(IPRVersion, pk=ipr_pk)
    upload = get_object_or_404(UploadedForm, pk=upload_id, ipr_version=ipr)
    
    if upload.status == 'error':
        messages.error(request, 'Форма содержит ошибки. Удалите её.')
        return redirect('ipr_upload_list', pk=ipr.pk)

    try:
        # Получаем тяжелые данные из связанной таблицы
        try:
            raw_data = upload.rawdata.data
        except UploadedFormRawData.DoesNotExist:
            raise ValueError("Для этой формы не найдены сырые данные. Удалите её и загрузите заново.")

        header_row_index = -1
        col_indices = {'code': -1, 'name': -1, 'stage': -1, 'year_start': -1, 'year_end': -1, 'hier': -1}
        
        # 1. Ищем шапку
        for i, row in enumerate(raw_data):
            row_str = [str(cell).lower().strip() for cell in row]
            if any('идентификатор' in cell for cell in row_str):
                header_row_index = i
                for j, cell in enumerate(row_str):
                    if 'идентификатор' in cell: col_indices['code'] = j
                    elif 'наименование' in cell and col_indices['name'] == -1: col_indices['name'] = j
                    elif 'стадия' in cell: col_indices['stage'] = j
                    elif 'год начала' in cell: col_indices['year_start'] = j
                    elif 'год окончания' in cell: col_indices['year_end'] = j
                    elif 'номер группы' in cell: col_indices['hier'] = j
                break
        
        if header_row_index == -1:
            raise ValueError("Не удалось найти строку с заголовками (идентификатор проекта).")

        # 2. Собираем коды для проверки на дубли
        project_codes = []
        for row in raw_data[header_row_index + 1:]:
            if not row or len(row) <= col_indices['code']: continue
            code = str(row[col_indices['code']]).strip()
            if not code or code.lower() in ['нд', '', 'none', 'г']: continue
            if len(row) >= 3 and str(row[0]).strip() == '1' and str(row[1]).strip() == '2': continue
            project_codes.append(code)

        # 3. Проверка на дубли
        duplicates = set([x for x in project_codes if project_codes.count(x) > 1])
        if duplicates:
            raise ValueError(f"Найдены дубли проектов в форме: {', '.join(list(duplicates)[:5])}... Создание отменено.")

        if upload.reg_form.form_type != 'no_projects' and len(project_codes) == 0:
            raise ValueError("Форма данного типа должна содержать проекты, но их не найдено.")

        # 4. ОПТИМИЗАЦИЯ: Готовим данные для bulk_create
        # Загружаем существующие проекты в память (словарь по коду)
        existing_projects = {p.project_code: p for p in Project.objects.filter(tso=ipr.tso, subject_rf=ipr.subject_rf)}
        
        new_projects = []
        new_project_versions = []
        links_to_create = []
        
        # Сначала создадим/найдем все мастер-проекты
        for row in raw_data[header_row_index + 1:]:
            if not row or len(row) <= max(col_indices.values()): continue
            code = str(row[col_indices['code']]).strip()
            if not code or code.lower() in ['нд', '', 'none', 'г']: continue
            if len(row) >= 3 and str(row[0]).strip() == '1' and str(row[1]).strip() == '2': continue

            if code not in existing_projects:
                new_project = Project(tso=ipr.tso, subject_rf=ipr.subject_rf, project_code=code)
                new_projects.append(new_project)
                existing_projects[code] = new_project # Кладем в словарь, чтобы не дублировать
        
        # Сохраняем новые проекты одной пачкой
        if new_projects:
            Project.objects.bulk_create(new_projects, ignore_conflicts=True)
            # Перезапрашиваем из БД, чтобы получить ID
            existing_projects = {p.project_code: p for p in Project.objects.filter(tso=ipr.tso, subject_rf=ipr.subject_rf)}

        # Теперь собираем версии проектов
        existing_versions = {pv.project.project_code: pv for pv in ProjectVersion.objects.filter(ipr_version=ipr).select_related('project')}
        
        for row in raw_data[header_row_index + 1:]:
            if not row or len(row) <= max(col_indices.values()): continue
            code = str(row[col_indices['code']]).strip()
            if not code or code.lower() in ['нд', '', 'none', 'г']: continue
            if len(row) >= 3 and str(row[0]).strip() == '1' and str(row[1]).strip() == '2': continue
            
            if code not in existing_versions:
                project = existing_projects.get(code)
                if project:
                    pv = ProjectVersion(project=project, ipr_version=ipr)
                    new_project_versions.append(pv)
                    existing_versions[code] = pv
        
        if new_project_versions:
            ProjectVersion.objects.bulk_create(new_project_versions, ignore_conflicts=True)
            # Перезапрашиваем
            existing_versions = {pv.project.project_code: pv for pv in ProjectVersion.objects.filter(ipr_version=ipr).select_related('project')}

        # Наконец, создаем связи ProjectFormLink
        for row in raw_data[header_row_index + 1:]:
            if not row or len(row) <= max(col_indices.values()): continue
            code = str(row[col_indices['code']]).strip()
            if not code or code.lower() in ['нд', '', 'none', 'г']: continue
            if len(row) >= 3 and str(row[0]).strip() == '1' and str(row[1]).strip() == '2': continue

            hier_code = str(row[col_indices['hier']]).strip() if col_indices['hier'] != -1 else ''
            hierarchy_node = None
            if hier_code:
                hierarchy_node = HierarchyNode.objects.filter(code=hier_code, project_assign_level=2).first()

            pv = existing_versions.get(code)
            if pv:
                links_to_create.append(ProjectFormLink(
                    project_version=pv,
                    uploaded_form=upload,
                    hierarchy_node=hierarchy_node
                ))

        if links_to_create:
            ProjectFormLink.objects.bulk_create(links_to_create, ignore_conflicts=True)

        # СБРОС РЕЗУЛЬТАТОВ СВЕРКИ
        ReconciliationResult.objects.filter(ipr_version=ipr).delete()
        ipr.reconciliation_status = 'NOT_RUN'
        ipr.save()
              
        upload.status = 'projects_created'
        upload.save()

        messages.success(request, f'Проекты успешно созданы. Обработано проектов: {len(project_codes)}.')
        
    except Exception as e:
        upload.status = 'error'
        upload.error_log = str(e)
        upload.save()
        messages.error(request, f'Ошибка создания проектов: {e}')

    return redirect('ipr_upload_list', pk=ipr.pk)

def delete_uploaded_file(request, ipr_pk, upload_id):
    """Удаляет загруженный файл и запускает быстрый сборщик мусора."""
    upload = get_object_or_404(UploadedForm, pk=upload_id, ipr_version_id=ipr_pk)
    file_name = upload.file_name
    
    # Шаг 1. Удаляем саму форму (связи ProjectFormLink удалятся автоматически)
    upload.delete()

    # СБРОС РЕЗУЛЬТАТОВ СВЕРКИ
    ReconciliationResult.objects.filter(ipr_version_id=ipr_pk).delete()
    ipr = IPRVersion.objects.get(pk=ipr_pk)
    ipr.reconciliation_status = 'NOT_RUN'
    ipr.save()
    
    # Шаг 2. Находим все "осиротевшие" версии проектов (у которых больше нет связей с формами)
    orphan_versions_qs = ProjectVersion.objects.filter(
        ipr_version_id=ipr_pk,
        form_links__isnull=True
    )
    
    # Запоминаем ID проектов, которые могут стать сиротами, ДО удаления версий
    affected_project_ids = list(orphan_versions_qs.values_list('project_id', flat=True))
    
    # Шаг 3. Пакетно удаляем осиротевшие версии
    deleted_versions_count = orphan_versions_qs.count()
    if deleted_versions_count > 0:
        orphan_versions_qs.delete()
    
    # Шаг 4. Находим мастер-проекты, у которых вообще не осталось версий, и пакетно удаляем их
    deleted_projects_count = 0
    if affected_project_ids:
        # Берем только те проекты, у которых версий больше нет
        orphan_projects_qs = Project.objects.filter(
            id__in=affected_project_ids, 
            versions__isnull=True
        )
        deleted_projects_count = orphan_projects_qs.count()
        if deleted_projects_count > 0:
            orphan_projects_qs.delete()
            
    messages.success(request, f'Файл "{file_name}" удален. Очищено "осиротевших" версий: {deleted_versions_count}, проектов: {deleted_projects_count}.')
    
    return redirect('ipr_upload_list', pk=ipr_pk)


from collections import defaultdict
  
def reconcile_projects(request, ipr_pk):
    """Запускает расчет сверки в фоновом режиме и сразу возвращает ответ."""
    ipr = get_object_or_404(IPRVersion, pk=ipr_pk)
    
    if ipr.is_reconciling:
        messages.warning(request, 'Расчет уже выполняется. Пожалуйста, подождите.')
        return redirect('ipr_upload_list', pk=ipr.pk)

    # Ставим флаг, что расчет начат
    ipr.is_reconciling = True
    ipr.save()

    # Запускаем фоновый поток
    t = threading.Thread(target=_do_reconcile_in_thread, args=(ipr_pk,))
    t.daemon = True
    t.start()

    messages.info(request, 'Запущен расчет сверки в фоновом режиме. Вы можете продолжать работу на других вкладках.')
    return redirect('ipr_upload_list', pk=ipr.pk)


def _do_reconcile_in_thread(ipr_pk):
    """Внутренняя функция, которая крутится в фоне."""
    try:
        ipr = IPRVersion.objects.get(pk=ipr_pk)
        
        main_form = UploadedForm.objects.filter(ipr_version=ipr, reg_form__is_main=True).first()
        if not main_form or main_form.status == 'pending':
            raise ValueError("Основная форма не загружена.")
        if not main_form.project_links.exists():
            raise ValueError("По основной форме не созданы проекты.")

        # Очистка старых результатов
        ReconciliationResult.objects.filter(ipr_version=ipr).delete()

        forms = list(UploadedForm.objects.filter(ipr_version=ipr, project_links__isnull=False).distinct().select_related('reg_form'))
        
        # Загружаем связи как словари (для скорости)
        all_links = ProjectFormLink.objects.filter(
            uploaded_form__in=forms
        ).values(
            'uploaded_form_id',
            'project_version__project_id',
            'project_version__project__project_code',
            'hierarchy_node__code'
        )
        
        project_ids = set(link['project_version__project_id'] for link in all_links)
        projects_dict = {p.id: p for p in Project.objects.filter(id__in=project_ids)}

        links_by_form = defaultdict(list)
        for link in all_links:
            links_by_form[link['uploaded_form_id']].append(link)

        matrix = {}
        project_index = defaultdict(list)

        # --- ШАГ 1. Основная форма ---
        for link in links_by_form.get(main_form.id, []):
            proj_code = link['project_version__project__project_code']
            proj_id = link['project_version__project_id']
            hier_code = link['hierarchy_node__code'] or ''
            key = (proj_code, hier_code)
            
            matrix[key] = {
                'project': projects_dict.get(proj_id),
                'hier': hier_code,
                'statuses': {main_form.id: 'GREEN_PLUS'},
                'errors': []
            }
            project_index[proj_code].append(key)

        # --- ШАГ 2. Доп. формы ---
        for form in forms:
            if form.id == main_form.id: continue
            is_branch = form.reg_form.form_type == 'branch_projects'
            allowed_nodes = [n.code for n in form.reg_form.hierarchy_nodes.all()]
            
            for link in links_by_form.get(form.id, []):
                proj_code = link['project_version__project__project_code']
                hier_code = link['hierarchy_node__code'] or ''
                key = (proj_code, hier_code)
                
                is_valid_branch = True
                if is_branch and hier_code not in allowed_nodes:
                    is_valid_branch = False
                    
                if key in matrix:
                    main_status = matrix[key]['statuses'].get(main_form.id)
                    if main_status == 'RED_MINUS':
                        pass 
                    else:
                        if form.id not in matrix[key]['statuses']:
                            matrix[key]['statuses'][form.id] = 'PURPLE_PLUS' if not is_valid_branch else 'GREEN_PLUS'
                            if not is_valid_branch:
                                matrix[key]['errors'].append(f'{form.reg_form.name}: иерархия не соответствует форме раскрытия')
                else:
                    project_in_main_key = project_index.get(proj_code, [None])[0]
                    
                    if project_in_main_key:
                        matrix[key] = {
                            'project': projects_dict.get(link['project_version__project_id']),
                            'hier': hier_code,
                            'statuses': {main_form.id: 'ORANGE_MINUS', form.id: 'PURPLE_PLUS' if not is_valid_branch else 'ORANGE_PLUS'},
                            'errors': [f'{form.reg_form.name}: сочетание проект + иерархия не соответствует основной форме']
                        }
                        if not is_valid_branch:
                            matrix[key]['errors'].append(f'{form.reg_form.name}: иерархия не соответствует форме раскрытия')
                        if form.id not in matrix[project_in_main_key]['statuses']:
                            matrix[project_in_main_key]['statuses'][form.id] = 'ORANGE_MINUS'
                            matrix[project_in_main_key]['errors'].append(f'{form.reg_form.name}: сочетание проект + иерархия не соответствует основной форме')
                    else:
                        matrix[key] = {
                            'project': projects_dict.get(link['project_version__project_id']),
                            'hier': hier_code,
                            'statuses': {main_form.id: 'RED_MINUS', form.id: 'PURPLE_PLUS' if not is_valid_branch else 'RED_PLUS'}, 
                            'errors': [f'{form.reg_form.name}: нет проекта в основной форме']
                        }
                        if not is_valid_branch:
                            matrix[key]['errors'].append(f'{form.reg_form.name}: иерархия не соответствует форме раскрытия')

        # --- ШАГ 3. Обратная проверка ---
        for form in forms:
            if form.id == main_form.id: continue
            is_branch = form.reg_form.form_type == 'branch_projects'
            allowed_nodes = [n.code for n in form.reg_form.hierarchy_nodes.all()]
            
            for key, data in matrix.items():
                if form.id not in data['statuses']:
                    main_status = data['statuses'].get(main_form.id)
                    if main_status != 'GREEN_PLUS': continue 

                    if form.reg_form.form_type == 'all_projects':
                        data['statuses'][form.id] = 'RED_MINUS'
                        data['errors'].append(f'{form.reg_form.name}: нет проекта в дополнительной форме')
                    elif is_branch and data['hier'] in allowed_nodes:
                        data['statuses'][form.id] = 'RED_MINUS'
                        data['errors'].append(f'{form.reg_form.name}: нет проекта в дополнительной форме')

        # --- ШАГ 4. Сохранение ---
        has_errors = False
        results_to_create = []
        for key, data in matrix.items():
            overall = 'OK' if all(s == 'GREEN_PLUS' for s in data['statuses'].values()) else 'ERROR'
            if overall == 'ERROR': has_errors = True
            notes = '; '.join(sorted(list(set(data['errors']))))
            
            results_to_create.append(ReconciliationResult(
                ipr_version=ipr,
                project=data['project'],
                hierarchy_code=data['hier'],
                overall_status=overall,
                form_statuses={str(k): v for k, v in data['statuses'].items()},
                error_notes=notes
            ))

        if results_to_create:
            ReconciliationResult.objects.bulk_create(results_to_create, batch_size=2000)

        ipr.reconciliation_status = 'ERROR' if has_errors else 'OK'
        ipr.is_reconciling = False
        ipr.save()

    except Exception as e:
        ipr = IPRVersion.objects.get(pk=ipr_pk)
        ipr.is_reconciling = False
        ipr.reconciliation_status = 'NOT_RUN'
        ipr.save()
        print(f"Ошибка в фоновом расчете: {e}")
    finally:
        connection.close()


def project_reconciliation_matrix(request, ipr_pk):
    """Отображает матрицу сверки проектов."""
    ipr = get_object_or_404(IPRVersion, pk=ipr_pk)
    
    # Получаем параметры фильтрации из URL
    filter_q = request.GET.get('q', '').strip()
    filter_status = request.GET.get('status', '').strip()
    filter_error_q = request.GET.get('error_q', '').strip()
    
    # Параметры сортировки
    sort_key = request.GET.get('sort', '')
    sort_dir = request.GET.get('dir', 'asc')

    # Базовый запрос
    results = ReconciliationResult.objects.filter(ipr_version=ipr).select_related('project')

    # Применяем фильтры
    if filter_q:
        results = results.filter(Q(project__project_code__icontains=filter_q) | Q(hierarchy_code__icontains=filter_q))
    if filter_status:
        results = results.filter(overall_status=filter_status)
    if filter_error_q:
        results = results.filter(error_notes__icontains=filter_error_q)

    # Применяем сортировку
    if sort_key:
        sort_mapping = {
            'project': 'project__project_code',
            'hier': 'hierarchy_code',
            'status': 'overall_status',
            'notes': 'error_notes',
        }
        db_field = sort_mapping.get(sort_key)
        
        if db_field:
            if sort_dir == 'desc':
                db_field = '-' + db_field
            results = results.order_by(db_field)
        else:
            results = results.order_by('-overall_status', 'project__project_code')
    else:
        results = results.order_by('-overall_status', 'project__project_code')

    # --- ГИБКАЯ ПАГИНАЦИЯ ---
    per_page_param = request.GET.get('per_page', '50')
    
    if per_page_param == 'all':
        per_page = results.count()
        if per_page > 5000:
            per_page = 5000
    else:
        try:
            per_page = int(per_page_param)
        except ValueError:
            per_page = 50

    paginator = Paginator(results, per_page)
    page_number = request.GET.get('page')
    page_obj = paginator.get_page(page_number)
    
    current_per_page = request.GET.get('per_page', '50')

    if not results.exists():
        messages.info(request, 'Результатов проверки не найдено (или они не соответствуют фильтрам).')
        return render(request, 'core/reconcile_matrix.html', {
            'ipr': ipr, 'rows': [], 'forms': [], 
            'filter_q': filter_q, 'filter_status': filter_status, 'filter_error_q': filter_error_q,
            'current_per_page': current_per_page
        })

    # 1. Собираем ID форм и сами формы для заголовков
    form_ids = set()
    for res in page_obj:
        form_ids.update(res.form_statuses.keys())
        
    forms = UploadedForm.objects.filter(id__in=form_ids).select_related('reg_form').annotate(
        form_num_float=Cast('reg_form__form_number', FloatField())
    ).order_by('-reg_form__is_main', 'form_num_float')

    # 2. Формируем строки для таблицы
    rows = []
    for res in page_obj:
        row = {
            'project_code': res.project.project_code,
            'hierarchy_code': res.hierarchy_code or '-',
            'overall_status': res.overall_status,
            'error_notes': res.error_notes,
            'cells': []
        }
        
        # Проходим по всем формам
        for form in forms:
            status_code = res.form_statuses.get(str(form.id), '')
            
            display_text = ''
            color = 'black'
            if status_code == 'GREEN_PLUS':
                display_text = 'bi-plus-circle-fill'
                color = '#198754'
            elif status_code == 'RED_MINUS':
                display_text = 'bi-dash-circle-fill'
                color = '#dc3545'
            elif status_code == 'ORANGE_MINUS':
                display_text = 'bi-dash-circle-fill'
                color = '#fd7e14'
            elif status_code == 'RED_PLUS':
                display_text = 'bi-plus-circle-fill'
                color = '#dc3545'
            elif status_code == 'ORANGE_PLUS':
                display_text = 'bi-plus-circle-fill'
                color = '#fd7e14'
            elif status_code == 'PURPLE_PLUS':
                display_text = 'bi-plus-circle-fill'
                color = '#9c27b0'
                
            row['cells'].append({'text': display_text, 'color': color, 'form_id': form.id})

        rows.append(row)

    context = {
        'ipr': ipr,
        'rows': rows,
        'forms': forms,
        'page_obj': page_obj,
        'current_per_page': current_per_page,
        'filter_q': filter_q,
        'filter_status': filter_status,
        'filter_error_q': filter_error_q,
        'sort_key': sort_key,
        'sort_dir': sort_dir,
    }
    return render(request, 'core/reconcile_matrix.html', context)

def export_reconcile_matrix(request, ipr_pk):
    """Выгрузка матрицы сверки в Excel."""
    ipr = get_object_or_404(IPRVersion, pk=ipr_pk)
    
    filter_q = request.GET.get('q', '').strip()
    filter_status = request.GET.get('status', '').strip()
    filter_error_q = request.GET.get('error_q', '').strip()

    results = ReconciliationResult.objects.filter(ipr_version=ipr).select_related('project')
    if filter_q:
        results = results.filter(Q(project__project_code__icontains=filter_q) | Q(hierarchy_code__icontains=filter_q))
    if filter_status:
        results = results.filter(overall_status=filter_status)
    if filter_error_q:
        results = results.filter(error_notes__icontains=filter_error_q)

    results = results.order_by('-overall_status', 'project__project_code')
    
    form_ids = set()
    for res in results:
        form_ids.update(res.form_statuses.keys())
    forms = UploadedForm.objects.filter(id__in=form_ids).select_related('reg_form').annotate(
        form_num_float=Cast('reg_form__form_number', FloatField())
    ).order_by('-reg_form__is_main', 'form_num_float')

    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet(title="Сверка проектов")    
    ws = wb.active
   
    headers = ['Проект', 'Иерархия', 'Общий статус']
    for form in forms:
        header_name = f"Форма {form.reg_form.form_number}"
        if form.reg_form.is_main:
            header_name += " (Осн)"
        headers.append(header_name)
    headers.append('Примечание')
    
    ws.append(headers)

    fill_green = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    fill_red = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    fill_orange = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
    fill_purple = PatternFill(start_color="E4DFEC", end_color="E4DFEC", fill_type="solid")

    for res in results:
        # Создаем ячейки вручную
        row_cells = []
        
        # Первые 3 столбца (Проект, Иерархия, Статус)
        row_cells.append(WriteOnlyCell(ws, value=res.project.project_code))
        row_cells.append(WriteOnlyCell(ws, value=res.hierarchy_code or '-'))
        row_cells.append(WriteOnlyCell(ws, value='Без ошибок' if res.overall_status == 'OK' else 'Ошибка'))
        
        # Столбцы форм
        for form in forms:
            status_code = res.form_statuses.get(str(form.id), '')
            
            symbol = ''
            fill_style = None
            
            if status_code == 'GREEN_PLUS':
                symbol = '+'
                fill_style = fill_green
            elif status_code == 'RED_MINUS':
                symbol = '-'
                fill_style = fill_red
            elif status_code == 'ORANGE_MINUS':
                symbol = '-'
                fill_style = fill_orange
            elif status_code in ['RED_PLUS', 'ORANGE_PLUS', 'PURPLE_PLUS']:
                symbol = '+'
                fill_style = fill_purple if status_code == 'PURPLE_PLUS' else (fill_red if status_code == 'RED_PLUS' else fill_orange)
            else:
                symbol = ''
                fill_style = None
                
            cell = WriteOnlyCell(ws, value=symbol)
            if fill_style:
                cell.fill = fill_style
            row_cells.append(cell)
            
        # Последний столбец (Примечание)
        row_cells.append(WriteOnlyCell(ws, value=res.error_notes))
        
        # Добавляем строку в лист
        ws.append(row_cells)


    for col_num, header in enumerate(headers, 1):
        col_letter = get_column_letter(col_num)
        ws.column_dimensions[col_letter].width = 25 if col_num > 2 else 15

    response = HttpResponse(
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )
    timestamp = datetime.now().strftime('%Y%m%d-%H%M%S')
    file_name = f"Сверка проектов: {ipr.code} - {timestamp}.xlsx"
    
    encoded_filename = urllib.parse.quote(file_name)
    response['Content-Disposition'] = f"attachment; filename*=UTF-8''{encoded_filename}"

    wb.save(response)
    
    return response

