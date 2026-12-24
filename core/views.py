import os
import threading

# Глобальная блокировка для записи в БД (чтобы SQLite не падала)
db_write_lock = threading.Lock()

import time
import openpyxl
import json
import urllib.parse
import tempfile

# Глобальная блокировка для записи в БД (чтобы SQLite не падала)
db_write_lock = threading.Lock()

from io import BytesIO
from urllib.parse import quote

from django.contrib.auth.decorators import login_required

from django.db import connections
from django.shortcuts import render, redirect, get_object_or_404
from django.contrib import messages
from django.db.models import Q, Max
from django.http import HttpResponse
from datetime import datetime
from django.contrib.auth.models import User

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
    InterpretedData, UnifiedProjectData,
    ProjectFormLink, ReconciliationResult,
    Notification,
)


from .forms import IPRVersionForm, UserProfileForm

def norm_hier_name(s):
    """Нормализация наименования узла иерархии: схлопывание пробелов."""
    return ' '.join(str(s).split())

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
    if request.GET.get('author'):
        qs = qs.filter(created_by_id=request.GET['author'])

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
        'author_options': User.objects.filter(created_ipr_versions__isnull=False).distinct().order_by('username'),
        'filter_q': request.GET.get('q', ''),
        'filter_tso': request.GET.get('tso', ''),
        'filter_status': request.GET.get('status', ''),
        'filter_year': str(request.GET.get('year', '')),
        'filter_approved': request.GET.get('approved', ''),
        'filter_author': request.GET.get('author', ''),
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
    'created_by': ('Автор', lambda v: (v.created_by.get_full_name() or v.created_by.username) if v.created_by else '—'),    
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
            print(f"[CREATE] После form.save(): pk={obj.pk}, code={obj.code}, status={obj.status}")
            obj.created_by = request.user
            obj.save()            
            print(f"[CREATE] Перед вызовом generate_forms_for_ipr: status={obj.status}")
            generate_forms_for_ipr(obj)  # <--- ДОБАВИТЬ
            print(f"[CREATE] После вызова generate_forms_for_ipr")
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

def ipr_tech_info(request, pk):
    """Вкладка «Техническая информация» для версии ИПР."""
    obj = get_object_or_404(IPRVersion, pk=pk)
    
    # Счётчики
    forms_total = UploadedForm.objects.filter(ipr_version=obj).count()
    forms_loaded = UploadedForm.objects.filter(ipr_version=obj, status__in=['success', 'projects_created']).count()
    projects_count = ProjectVersion.objects.filter(ipr_version=obj).count()
    reconciliations_count = ReconciliationResult.objects.filter(ipr_version=obj).count()
    
    ctx = {
        'obj': obj,
        'forms_total': forms_total,
        'forms_loaded': forms_loaded,
        'projects_count': projects_count,
        'reconciliations_count': reconciliations_count,
    }
    return render(request, 'core/ipr_tech_info.html', ctx)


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
    """Удаление версии ИПР: проверка прав и процессов, затем запуск в фоне."""
    obj = get_object_or_404(IPRVersion, pk=pk)

    # --- Проверка прав: админ ИЛИ автор версии ---
    is_author = obj.created_by and obj.created_by == request.user
    if not (request.user.is_staff or is_author):
        messages.error(request, 'У вас нет прав на удаление этой версии ИПР. Доступно администратору или автору версии.')
        return redirect('ipr_list')

    # --- Проверка активных процессов ---
    active_ipr = IPRVersion.objects.filter(pk=pk).filter(
        Q(is_clearing=True) | Q(is_processing_projects=True) |
        Q(is_reconciling=True) | Q(is_deleting=True)
    ).exists()

    active_forms = UploadedForm.objects.filter(
        ipr_version_id=pk,
        status__in=['loading', 'creating_projects', 'deleting']
    ).exists()

    if active_ipr or active_forms:
        messages.error(request, '⛔ Нельзя удалить версию ИПР: выполняются фоновые процессы. Дождитесь их завершения.')
        return redirect('ipr_list')

    if request.method == 'POST':
        code = obj.code
        obj.is_deleting = True
        obj.save()

        t = threading.Thread(target=_do_delete_ipr_in_thread, args=(pk, request.user.id, code))
        t.daemon = True
        t.start()

        messages.info(request, f'Запущено удаление версии ИПР «{code}» в фоновом режиме.')
        return redirect('ipr_list')

    # GET — показываем подтверждение
    counts = {
        'forms': UploadedForm.objects.filter(ipr_version=obj).count(),
        'projects': ProjectVersion.objects.filter(ipr_version=obj).count(),
        'reconciliations': ReconciliationResult.objects.filter(ipr_version=obj).count(),
    }
    return render(request, 'core/ipr_confirm_delete.html', {'obj': obj, 'counts': counts})

def _do_delete_ipr_in_thread(ipr_pk, user_id, code):
    """Фоновое каскадное удаление версии ИПР и всех связанных данных."""
    ipr = None
    try:
        ipr = IPRVersion.objects.get(pk=ipr_pk)

        # 1. Удаляем тяжелые данные форм (JSON)
        UploadedFormRawData.objects.filter(uploaded_form__ipr_version=ipr).delete()

        # 2. Удаляем связи проектов с формами
        ProjectFormLink.objects.filter(uploaded_form__ipr_version=ipr).delete()

        # 3. Удаляем все загруженные формы этой версии
        UploadedForm.objects.filter(ipr_version=ipr).delete()

        # 4. Удаляем результаты сверки
        ReconciliationResult.objects.filter(ipr_version=ipr).delete()

        # 5. Собираем версии проектов и их проекты (для возможной чистки сирот)
        project_versions = list(ProjectVersion.objects.filter(ipr_version=ipr))
        affected_project_ids = set(pv.project_id for pv in project_versions)

        # 6. Удаляем версии проектов
        ProjectVersion.objects.filter(ipr_version=ipr).delete()

        # 7. Удаляем мастер-проекты, у которых не осталось ни одной версии
        if affected_project_ids:
            orphan_projects = Project.objects.filter(
                id__in=affected_project_ids,
                versions__isnull=True
            )
            orphan_projects.delete()

        # 8. Удаляем саму версию ИПР
        ipr.delete()

        # 9. Уведомление пользователю
        if user_id:
            Notification.objects.create(
                user_id=user_id,
                message=f"Версия ИПР «{code}» удалена."
            )

    except Exception as e:
        # Если что-то пошло не так — снимаем флаг (версия остаётся)
        if ipr:
            ipr.is_deleting = False
            ipr.save()
        if user_id:
            Notification.objects.create(
                user_id=user_id,
                message=f"Ошибка удаления версии ИПР «{code}»: {e}"
            )
        print(f"Ошибка при удалении версии ИПР в фоне: {e}")
    finally:
        from django.db import connection
        connection.close()

def ipr_copy(request, pk):
    src = get_object_or_404(IPRVersion, pk=pk)
    mode = request.GET.get('mode') or request.POST.get('mode')

    # === ВЕТКА 1: «Создать по образцу» (без форм, с редактированием) ===
    if mode == 'template':
        if request.method == 'POST':
            copy = IPRVersion(
                tso=src.tso, subject_rf=src.subject_rf,
                year_start=src.year_start, year_end=src.year_end,
                year_disclosure=src.year_disclosure,
                is_approved=False,
                planned_check_date=src.planned_check_date,
                created_by=request.user,
                note=(src.note + '\n\n[Копия с версии ' + src.code + ']').strip(),
            )
            try:
                copy.status = Status.objects.get(entity_type='версия ИПР', code='1')
            except Status.DoesNotExist:
                pass
            copy.save()
            messages.success(request, f'Создана копия: {copy.code}. Измените параметры и сохраните.')
            return redirect('ipr_edit', pk=copy.pk)
        return render(request, 'core/ipr_confirm_copy.html', {'obj': src})

    # === ВЕТКА 2: «Сделать версию текущей ИПР» (с выбором форм) ===
    if mode == 'copy':
        if request.method == 'POST':
            selected_ids = request.POST.getlist('copy_forms')
            create_projects = request.POST.get('create_projects') == 'on'

            copy = IPRVersion(
                tso=src.tso, subject_rf=src.subject_rf,
                year_start=src.year_start, year_end=src.year_end,
                year_disclosure=src.year_disclosure,
                is_approved=False,
                planned_check_date=src.planned_check_date,
                created_by=request.user,
                note=(src.note + '\n\n[Копия с версии ' + src.code + ']').strip(),
            )
            try:
                copy.status = Status.objects.get(entity_type='версия ИПР', code='1')
            except Status.DoesNotExist:
                pass
            copy.save()

            generate_forms_for_ipr(copy)

            can_copy_projects = (
                src.tso_id == copy.tso_id and
                src.subject_rf_id == copy.subject_rf_id and
                src.year_start == copy.year_start and
                src.year_end == copy.year_end and
                src.year_disclosure == copy.year_disclosure
            )

            copied_upload_ids = []
            if can_copy_projects:
                for src_uf_id in selected_ids:
                    src_uf = UploadedForm.objects.filter(
                        pk=src_uf_id, ipr_version=src,
                        status__in=['success', 'projects_created']
                    ).first()
                    if not src_uf:
                        continue

                    dst_uf = UploadedForm.objects.filter(
                        ipr_version=copy,
                        reg_form=src_uf.reg_form,
                        form_year=src_uf.form_year
                    ).first()
                    if not dst_uf:
                        continue

                    # Метаданные (статус НЕ копируем — ставим success)
                    dst_uf.file_name = src_uf.file_name
                    dst_uf.status = 'success'
                    dst_uf.progress_total = src_uf.progress_total
                    dst_uf.raw_row_count = src_uf.raw_row_count
                    dst_uf.error_log = src_uf.error_log
                    dst_uf.save()

                    # JSON
                    src_data = UploadedFormRawData.objects.filter(uploaded_form=src_uf).first()
                    if src_data:
                        UploadedFormRawData.objects.update_or_create(
                            uploaded_form=dst_uf,
                            defaults={'data': src_data.data}
                        )
                    copied_upload_ids.append(dst_uf.id)

            if create_projects and copied_upload_ids:
                t = threading.Thread(
                    target=_do_copy_projects_in_thread,
                    args=(copy.pk, copied_upload_ids, request.user.id)
                )
                t.daemon = True
                t.start()
                messages.info(request, f'Создана копия: {copy.code}. Запущено создание проектов в фоне.')
            else:
                messages.success(request, f'Создана копия: {copy.code}')

            return redirect('ipr_detail', pk=copy.pk)

        candidates = _get_copy_candidates(src)
        return render(request, 'core/ipr_copy_select.html', {
            'src': src,
            'candidates': candidates,
        })

    # === ВЕТКА 3: Первый экран — выбор, что делать ===
    return render(request, 'core/ipr_copy_choice.html', {'src': src})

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
    print(f"[GEN] === Запуск генерации для ИПР {ipr_version.code} (pk={ipr_version.pk}) ===")
    print(f"[GEN] status={ipr_version.status}, regenerate_forms={ipr_version.status.regenerate_forms if ipr_version.status else 'НЕТ СТАТУСА'}")
    print(f"[GEN] year_start={ipr_version.year_start}, year_end={ipr_version.year_end}, year_disclosure={ipr_version.year_disclosure}")

    # Проверяем статус: нужно ли перегенерировать?
    if ipr_version.status and not ipr_version.status.regenerate_forms:
        print("[GEN] ВЫХОД: статус запрещает перегенерацию")
        return  

    # 1. Создаем/обновляем активные формы
    active_forms = RegForm.objects.filter(is_active=True)
    print(f"[GEN] Активных форм в справочнике: {active_forms.count()}")
    for reg_form in active_forms:
        form_years = parse_form_years(
            reg_form.form_year, ipr_version.year_start, ipr_version.year_end, ipr_version.year_disclosure
        )
        print(f"[GEN]   Форма '{reg_form.name}': form_year='{reg_form.form_year}' -> годы={form_years}")

        for f_year in form_years:
            # Ищем существующие записи
            qs = UploadedForm.objects.filter(
                ipr_version=ipr_version, 
                reg_form=reg_form, 
                form_year=f_year
            )
            
            if qs.exists():
                # Берем первую запись
                obj = qs.first()
                if obj.is_excluded:
                    obj.is_excluded = False
                    obj.save()
                
                # Если есть дубликаты (больше 1), удаляем лишние
                if qs.count() > 1:
                    for dup in qs[1:]:
                        dup.delete()
            else:
                # Создаем новую
                UploadedForm.objects.create(
                    ipr_version=ipr_version, 
                    reg_form=reg_form, 
                    form_year=f_year, 
                    status='pending', 
                    is_excluded=False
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

def check_forms_consistency(ipr_version):
    """Проверяет, соответствует ли текущий список форм настройкам справочника."""
    # Если статус запрещает перегенерацию, то мы не проверяем отличия (считаем, что всё ок)
    if ipr_version.status and not ipr_version.status.regenerate_forms:
        return False

    # 1. Проверяем, все ли активные формы из справочника есть в списке
    active_forms = RegForm.objects.filter(is_active=True)
    for reg_form in active_forms:
        form_years = parse_form_years(
            reg_form.form_year, ipr_version.year_start, ipr_version.year_end, ipr_version.year_disclosure
        )
        for f_year in form_years:
            if not UploadedForm.objects.filter(
                ipr_version=ipr_version, 
                reg_form=reg_form, 
                form_year=f_year
            ).exists():
                return True  # Нашли форму, которой нет в списке

    # 2. Проверяем, нет ли в списке лишних (неактивных) форм
    all_uploaded = UploadedForm.objects.filter(ipr_version=ipr_version)
    for uf in all_uploaded:
        if not uf.reg_form.is_active and not uf.is_excluded:
            return True  # Нашли форму, которая стала неактивной, но не помечена

    # 3. (Опционально) Можно проверить лишние годы, но пока ограничимся этим.
    
    return False  # Отличий не найдено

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
    'form': ('Форма', lambda v: v.reg_form.sheet_name or v.reg_form.form_number),
    'year': ('Год формы', lambda v: v.form_year or '-'),
    'type': ('Тип', lambda v: v.reg_form.get_form_type_display()),
    'projects': ('Проектов', lambda v: v.progress_total or 0),
    'rows': ('Строк', lambda v: v.raw_row_count or 0),
    'status': ('Статус', lambda v: v.get_status_display()),
    'excluded': ('Исключена', lambda v: 'Да' if v.is_excluded else 'Нет'),
}

def ipr_upload_list(request, pk):
    ipr = get_object_or_404(IPRVersion, pk=pk)
    
    # Убрали автогенерацию! Теперь только проверяем отличия.
    has_form_differences = check_forms_consistency(ipr)
    
    # ... дальше идет твой код с qs = UploadedForm.objects... (фильтры, сортировка) ...
    
    ctx = {
        # ... твои текущие поля ...
        'has_form_differences': has_form_differences, # <--- ДОБАВИТЬ
    }

    # ... дальше идет твой код с qs = UploadedForm.objects...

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
        'has_form_differences': has_form_differences, 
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

def regenerate_forms(request, ipr_pk):
    ipr = get_object_or_404(IPRVersion, pk=ipr_pk)
    
    if ipr.status and not ipr.status.allows_project_actions:
        messages.error(request, 'Текущий статус ИПР запрещает перегенерацию форм.')
        return redirect('ipr_upload_list', pk=ipr.pk)
        
    if ipr.status and not ipr.status.regenerate_forms:
        messages.error(request, 'Текущий статус ИПР запрещает перегенерацию форм.')
        return redirect('ipr_upload_list', pk=ipr.pk)
        
    generate_forms_for_ipr(ipr)
    messages.success(request, 'Перечень форм успешно актуализирован.')
    return redirect('ipr_upload_list', pk=ipr.pk)

from django.db import connections

def shutdown_app(request):
    """Безопасное завершение работы сервера с проверкой активных процессов."""
    
    # 1. Проверка прав (только админ)
    if not request.user.is_authenticated or not request.user.is_staff:
        messages.error(request, 'У вас нет прав на завершение работы программы.')
        return redirect('home')

    # 2. Проверка активных фоновых процессов в ИПР
    active_ipr = IPRVersion.objects.filter(
        Q(is_clearing=True) | Q(is_processing_projects=True) |
        Q(is_reconciling=True) | Q(is_deleting=True)
    )
    
    # 3. Проверка активных процессов в формах
    active_forms = UploadedForm.objects.filter(
        status__in=['loading', 'creating_projects', 'deleting']
    ).select_related('ipr_version', 'reg_form')

    # 4. Если что-то найдено — блокируем завершение
    if active_ipr.exists() or active_forms.exists():
        error_msg = "⛔ Нельзя завершить работу: выполняются фоновые процессы.\n\n"
        
        for ipr in active_ipr:
            if ipr.is_reconciling:
                error_msg += f"- ИПР {ipr.code}: идет расчет сверки\n"
            if ipr.is_processing_projects:
                error_msg += f"- ИПР {ipr.code}: создаются/удаляются проекты\n"
            if ipr.is_clearing:
                error_msg += f"- ИПР {ipr.code}: идет очистка данных\n"
            if ipr.is_deleting:
                error_msg += f"- ИПР {ipr.code}: идет удаление версии\n"                
                
        for form in active_forms:
            error_msg += f"- Форма {form.reg_form.name} (ИПР {form.ipr_version.code}): {form.get_status_display()}\n"
            
        error_msg += "\nДождитесь завершения операций и попробуйте снова."
        messages.error(request, error_msg)
        return redirect(request.META.get('HTTP_REFERER', 'home'))

    # 5. Если процессов нет — запускаем завершение
    def kill_server():
        time.sleep(1.5) 
        print("Завершение работы приложения...")
        connections.close_all()
        os._exit(0) 
        
    threading.Thread(target=kill_server, daemon=True).start()
    return render(request, 'core/shutdown.html')

def upload_form_file(request, ipr_pk, form_id, year):
    if request.method == 'POST' and request.FILES.get('file'):
        ipr = get_object_or_404(IPRVersion, pk=ipr_pk)
        
        # ПРОВЕРКА СТАТУСА
        if ipr.status and not ipr.status.allows_project_actions:
            messages.error(request, 'Текущий статус ИПР запрещает загрузку файлов.')
            return redirect('ipr_upload_list', pk=ipr_pk)
            
        form = get_object_or_404(RegForm, pk=form_id)
        file = request.FILES['file']
        
        form_year_val = None if year in ['0', 'None', ''] else int(year)
        
        # 1. Сохраняем файл во временную папку
        temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx')
        for chunk in file.chunks():
            temp_file.write(chunk)
        temp_file.close()
        
        # === Многостраничная форма ===
        if form.is_multisheet:
            group_forms = list(RegForm.objects.filter(
                form_number=form.form_number, is_multisheet=True
            ))
            upload_ids = []
            with db_write_lock:
                for rf in group_forms:
                    uf, _ = UploadedForm.objects.update_or_create(
                        ipr_version=ipr,
                        reg_form=rf,
                        form_year=None,
                        defaults={
                            'file_name': file.name,
                            'status': 'loading',
                            'error_log': '',
                            'progress_total': 0,
                            'raw_row_count': 0,
                            'is_excluded': False,
                            'temp_file_path': temp_file.name,
                        }
                    )
                    upload_ids.append(uf.pk)
            
            t = threading.Thread(
                target=_process_multisheet_file,
                args=(temp_file.name, upload_ids, request.user.id)
            )
            t.daemon = True
            t.start()
            
            messages.info(
                request,
                f'Файл "{file.name}" (форма {form.form_number}) загружен. '
                f'Идёт обработка {len(upload_ids)} листов в фоновом режиме...'
            )
            return redirect('ipr_upload_list', pk=ipr_pk)
        
        # === Обычная форма (как раньше) ===
        with db_write_lock:
            form_obj, _ = UploadedForm.objects.update_or_create(
                ipr_version=ipr, 
                reg_form=form, 
                form_year=form_year_val,
                defaults={
                    'file_name': file.name,
                    'status': 'loading',
                    'error_log': '',
                    'progress_total': 0,
                    'raw_row_count': 0,
                    'is_excluded': False,
                    'temp_file_path': temp_file.name
                }
            )
        
        # 3. Запускаем фоновый поток
        t = threading.Thread(target=_process_uploaded_file, args=(form_obj.pk, request.user.id))
        t.daemon = True
        t.start()
        
        messages.info(request, f'Файл "{file.name}" загружен. Идет обработка в фоновом режиме...')

    return redirect('ipr_upload_list', pk=ipr_pk)

def _process_uploaded_file(upload_id, user_id=None):
    """Фоновая обработка загруженного файла."""
    try:
        upload = UploadedForm.objects.get(pk=upload_id)
        ipr = upload.ipr_version
        form = upload.reg_form
        
        # Читаем файл из временного пути
        import openpyxl, re
        wb = openpyxl.load_workbook(upload.temp_file_path, data_only=True)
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
        found_form_year = False if upload.form_year else True
        
        header_text = ""
        for check_row in raw_data[:30]:
            row_text = " ".join([str(c) for c in check_row if c])
            header_text += clean_text(row_text) + " "
        
        if "инвестиционная программа" in header_text and expected_tso in header_text:
            found_tso = True
            
        match_disclosure = re.search(r'год\s+раскрытия\s+информации[:\s]*(\d{4})', header_text)
        if match_disclosure and match_disclosure.group(1) == str(ipr.year_disclosure):
            found_year_disclosure = True
            
        if expected_form_name.split('.')[0].strip() in header_text:
            found_form_name = True
            
        if upload.form_year:
            match_form_year = re.search(r'на\s+(\d{4})\s+год', header_text)
            if match_form_year and match_form_year.group(1) == str(upload.form_year):
                found_form_year = True
        
        if not found_tso: raise ValueError("Название организации не совпадает с карточкой ИПР.")
        if not found_year_disclosure: raise ValueError(f"Не найден или не совпадает 'Год раскрытия информации: {ipr.year_disclosure}'.")
        if not found_form_name: raise ValueError(f"Не найдено название формы '{form.name}'.")
        if not found_form_year: raise ValueError(f"Не найден год формы 'на {upload.form_year} год'.")
        
        # Считываем проекты (уникальные коды)
        unique_codes = set()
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
                unique_codes.add(code)
        projects_count = len(unique_codes)

        # Сохраняем результаты (под блокировкой)
        with db_write_lock:
            upload.status = 'success'
            upload.progress_total = projects_count
            upload.raw_row_count = len(raw_data)
            
            temp_path = upload.temp_file_path
            upload.temp_file_path = '' 
            upload.save()
            
            UploadedFormRawData.objects.update_or_create(
                uploaded_form=upload,
                defaults={'data': raw_data}
            )
        
        # Удаляем временный файл (вне блокировки, так как это работа с диском)
        if temp_path and os.path.exists(temp_path):
            os.remove(temp_path)
        
        if user_id:
            Notification.objects.create(user_id=user_id, message=f"Форма «{upload.file_name}» успешно загружена.")
            
    except Exception as e:
        with db_write_lock:
            upload = UploadedForm.objects.get(pk=upload_id)
            upload.status = 'error'
            upload.error_log = str(e)
            upload.temp_file_path = ''
            upload.save()
        if user_id:
            Notification.objects.create(user_id=user_id, message=f"Ошибка загрузки формы: {e}")
    finally:
        from django.db import connection
        connection.close()

def _process_multisheet_file(temp_path, upload_ids, user_id=None):
    """
    Фоновая обработка многостраничной формы:
    один файл → несколько листов → несколько UploadedForm.
    Каждый лист обрабатывается независимо (частичный успех допускается).
    """
    import re
    
    results = []  # [(sheet_name, ok, error_text), ...]
    
    def clean_text(text):
        text = str(text).lower()
        text = re.sub(r'[«»"\'()]', '', text)
        text = re.sub(r'\s+', ' ', text)
        return text.strip()
    
    try:
        wb = openpyxl.load_workbook(temp_path, data_only=True)
    except Exception as e:
        for upload_id in upload_ids:
            try:
                with db_write_lock:
                    uf = UploadedForm.objects.get(pk=upload_id)
                    uf.status = 'error'
                    uf.error_log = f'Не удалось открыть файл: {e}'
                    uf.temp_file_path = ''
                    uf.save()
            except Exception:
                pass
        if user_id:
            Notification.objects.create(user_id=user_id,
                message=f"Ошибка загрузки многостраничной формы: {e}")
        if temp_path and os.path.exists(temp_path):
            try: os.remove(temp_path)
            except Exception: pass
        from django.db import connection
        connection.close()
        return
    
    try:
        for upload_id in upload_ids:
            try:
                upload = UploadedForm.objects.get(pk=upload_id)
                reg_form = upload.reg_form
                ipr = upload.ipr_version
                sheet_name = reg_form.sheet_name
                
                if sheet_name not in wb.sheetnames:
                    with db_write_lock:
                        upload.status = 'error'
                        upload.error_log = f'Лист «{sheet_name}» не найден в файле.'
                        upload.temp_file_path = ''
                        upload.save()
                    results.append((sheet_name, False, 'лист не найден'))
                    continue
                
                sheet = wb[sheet_name]
                raw_data = []
                for row in sheet.iter_rows(values_only=True):
                    clean_row = [str(c) if c is not None else "" for c in row]
                    raw_data.append(clean_row)
                
                # Валидация — по тем же правилам, что обычная форма
                expected_tso = clean_text(ipr.tso.full_name)
                expected_form_name = clean_text(reg_form.name)
                found_tso = False
                found_year_disclosure = False
                found_form_name = False
                
                header_text = ""
                for check_row in raw_data[:30]:
                    row_text = " ".join([str(c) for c in check_row if c])
                    header_text += clean_text(row_text) + " "
                
                if "инвестиционная программа" in header_text and expected_tso in header_text:
                    found_tso = True
                match_disclosure = re.search(r'год\s+раскрытия\s+информации[:\s]*(\d{4})', header_text)
                if match_disclosure and match_disclosure.group(1) == str(ipr.year_disclosure):
                    found_year_disclosure = True
                if expected_form_name.split('.')[0].strip() in header_text:
                    found_form_name = True
                
                if not found_tso:
                    raise ValueError("Название организации не совпадает с карточкой ИПР.")
                if not found_year_disclosure:
                    raise ValueError(f"Не найден или не совпадает 'Год раскрытия информации: {ipr.year_disclosure}'.")
                if not found_form_name:
                    raise ValueError(f"Не найдено название формы '{reg_form.name}'.")
                
                # Подсчёт уникальных проектов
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
                
                unique_codes = set()
                if header_idx != -1 and code_col != -1:
                    for row in raw_data[header_idx + 1:]:
                        if not row or len(row) <= code_col: continue
                        code = str(row[code_col]).strip()
                        name = str(row[name_col]).strip() if name_col != -1 else ""
                        if not code or code.lower() in ['нд', '', 'none', 'г']: continue
                        if len(row) >= 3 and str(row[0]).strip() == '1' and str(row[1]).strip() == '2' and str(row[2]).strip() == '3': continue
                        if code.isdigit() and name.isdigit(): continue
                        unique_codes.add(code)
                projects_count = len(unique_codes)
                
                with db_write_lock:
                    upload.status = 'success'
                    upload.progress_total = projects_count
                    upload.raw_row_count = len(raw_data)
                    upload.temp_file_path = ''
                    upload.save()
                    UploadedFormRawData.objects.update_or_create(
                        uploaded_form=upload,
                        defaults={'data': raw_data}
                    )
                results.append((sheet_name, True, None))
            
            except Exception as e:
                try:
                    with db_write_lock:
                        upload = UploadedForm.objects.get(pk=upload_id)
                        upload.status = 'error'
                        upload.error_log = str(e)
                        upload.temp_file_path = ''
                        upload.save()
                    results.append((upload.reg_form.sheet_name, False, str(e)))
                except Exception:
                    results.append(('?', False, str(e)))
    
    except Exception as e:
        # Внешняя ошибка — помечаем все «loading» как error
        for upload_id in upload_ids:
            try:
                with db_write_lock:
                    uf = UploadedForm.objects.get(pk=upload_id)
                    if uf.status == 'loading':
                        uf.status = 'error'
                        uf.error_log = f'Неожиданная ошибка: {e}'
                        uf.temp_file_path = ''
                        uf.save()
            except Exception:
                pass
    
    finally:
        if temp_path and os.path.exists(temp_path):
            try: os.remove(temp_path)
            except Exception: pass
        
        if user_id:
            ok_count = sum(1 for _, ok, _ in results if ok)
            total = len(results)
            errors = [(name, err) for name, ok, err in results if not ok]
            if not errors:
                Notification.objects.create(user_id=user_id,
                    message=f"Форма загружена: {ok_count} из {total} листов.")
            else:
                error_parts = '; '.join(f'{name}: {err}' for name, err in errors)
                Notification.objects.create(user_id=user_id,
                    message=f"Форма загружена: {ok_count} из {total} листов. Ошибки: {error_parts}")
        
        from django.db import connection
        connection.close()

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
    ipr = get_object_or_404(IPRVersion, pk=ipr_pk)
    
    if ipr.status and not ipr.status.allows_project_actions:
        messages.error(request, 'Текущий статус ИПР запрещает создание проектов.')
        return redirect('ipr_upload_list', pk=ipr.pk)
        
    upload = get_object_or_404(UploadedForm, pk=upload_id, ipr_version=ipr)
    
    if ipr.is_processing_projects or ipr.is_reconciling:
        messages.warning(request, 'Дождитесь завершения текущей операции с проектами.')
        return redirect('ipr_upload_list', pk=ipr.pk)

    if upload.status == 'error':
        messages.error(request, 'Форма содержит ошибки. Удалите её.')
        return redirect('ipr_upload_list', pk=ipr.pk)
        
    # Ставим флаг и промежуточный статус формы
    ipr.is_processing_projects = True
    upload.status = 'creating_projects'
    ipr.save()
    upload.save()
    
    # Запускаем поток
    t = threading.Thread(target=_do_create_projects_in_thread, args=(ipr_pk, upload_id, request.user.id))
    t.daemon = True
    t.start()
    
    messages.info(request, 'Запущено создание проектов в фоновом режиме.')
    return redirect('ipr_upload_list', pk=ipr.pk)

def _create_projects_for_one_upload(ipr, upload):
    """
    Создаёт проекты/версии/связи для одной формы (upload).
    НЕ управляет флагами is_processing_projects и НЕ отправляет уведомления —
    это делают вызывающие функции.
    Может бросить исключение (ValueError и др.) — обрабатывает вызывающий.
    """
    try:
        raw_data = upload.rawdata.data
    except UploadedFormRawData.DoesNotExist:
        raise ValueError("Для этой формы не найдены сырые данные.")

    header_row_index = -1
    col_indices = {'code': -1, 'name': -1, 'stage': -1, 'year_start': -1, 'year_end': -1, 'hier': -1}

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
        raise ValueError("Не удалось найти строку с заголовками.")

    project_codes = []
    for row in raw_data[header_row_index + 1:]:
        if not row or len(row) <= col_indices['code']: continue
        code = str(row[col_indices['code']]).strip()
        if not code or code.lower() in ['нд', '', 'none', 'г']: continue
        if len(row) >= 3 and str(row[0]).strip() == '1' and str(row[1]).strip() == '2': continue
        project_codes.append(code)

    duplicates = set([x for x in project_codes if project_codes.count(x) > 1])
    if duplicates:
        raise ValueError(f"Найдены дубли проектов: {', '.join(list(duplicates)[:5])}...")

    if upload.reg_form.form_type != 'no_projects' and len(project_codes) == 0:
        raise ValueError("Форма должна содержать проекты, но их не найдено.")

    existing_projects = {p.project_code: p for p in Project.objects.filter(tso=ipr.tso, subject_rf=ipr.subject_rf)}
    new_projects = []
    new_project_versions = []
    links_to_create = []

    for row in raw_data[header_row_index + 1:]:
        if not row or len(row) <= max(col_indices.values()): continue
        code = str(row[col_indices['code']]).strip()
        if not code or code.lower() in ['нд', '', 'none', 'г']: continue
        if len(row) >= 3 and str(row[0]).strip() == '1' and str(row[1]).strip() == '2': continue

        if code not in existing_projects:
            new_project = Project(tso=ipr.tso, subject_rf=ipr.subject_rf, project_code=code)
            new_projects.append(new_project)
            existing_projects[code] = new_project

    if new_projects:
        Project.objects.bulk_create(new_projects, ignore_conflicts=True)
        existing_projects = {p.project_code: p for p in Project.objects.filter(tso=ipr.tso, subject_rf=ipr.subject_rf)}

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
        project_ids = [pv.project_id for pv in new_project_versions]
        max_numbers = {
            row['project_id']: (row['m'] or 0)
            for row in ProjectVersion.objects
                .filter(project_id__in=project_ids)
                .values('project_id')
                .annotate(m=Max('version_number'))
        }

        for pv in new_project_versions:
            prev_max = max_numbers.get(pv.project_id, 0)
            pv.version_number = prev_max + 1
            pv.code = f"{pv.project.project_code}/V{pv.version_number:03d}"
            max_numbers[pv.project_id] = pv.version_number

        ProjectVersion.objects.bulk_create(new_project_versions, ignore_conflicts=True)
        existing_versions = {pv.project.project_code: pv for pv in ProjectVersion.objects.filter(ipr_version=ipr).select_related('project')}

    # --- Кэш узлов иерархии ---
    hier_by_code = {n.code: n for n in HierarchyNode.objects.all()}
    special_children = {}  # {parent_id: {нормализованное_имя: узел}}
    special_ids = [n.id for n in hier_by_code.values() if n.project_assign_level == 4]
    if special_ids:
        for child in HierarchyNode.objects.filter(parent_id__in=special_ids, project_assign_level=2):
            special_children.setdefault(child.parent_id, {})[norm_hier_name(child.name)] = child

    for i, row in enumerate(raw_data[header_row_index + 1:], start=header_row_index + 1):
        if not row or len(row) <= max(col_indices.values()): continue
        code = str(row[col_indices['code']]).strip()
        if not code or code.lower() in ['нд', '', 'none', 'г']: continue
        if len(row) >= 3 and str(row[0]).strip() == '1' and str(row[1]).strip() == '2': continue

        hier_code = str(row[col_indices['hier']]).strip() if col_indices['hier'] != -1 else ''
        hierarchy_node = None
        if hier_code:
            node = hier_by_code.get(hier_code)
            if node:
                if node.project_assign_level == 2:
                    hierarchy_node = node
                elif node.project_assign_level == 4:
                    # Ищем ближайшую Г сверху
                    g_name = None
                    for j in range(i - 1, header_row_index, -1):
                        g_row = raw_data[j]
                        if not g_row or len(g_row) <= max(col_indices['code'], col_indices['hier']):
                            continue
                        g_code = str(g_row[col_indices['code']]).strip()
                        if g_code.upper() == 'Г':
                            g_hier = str(g_row[col_indices['hier']]).strip() if col_indices['hier'] != -1 else ''
                            if g_hier == hier_code:
                                g_name = str(g_row[col_indices['name']]).strip() if col_indices['name'] != -1 else ''
                            break
                    if g_name is not None:
                        children = special_children.get(node.id, {})
                        found = children.get(norm_hier_name(g_name))
                        if found:
                            hierarchy_node = found
                # Флаги 0, 1, 3 → остаётся None

        pv = existing_versions.get(code)
        if pv:
            links_to_create.append(ProjectFormLink(
                project_version=pv,
                uploaded_form=upload,
                hierarchy_node=hierarchy_node
            ))

    if links_to_create:
        ProjectFormLink.objects.bulk_create(links_to_create, ignore_conflicts=True)

    ReconciliationResult.objects.filter(ipr_version=ipr).delete()
    ipr.reconciliation_status = 'NOT_RUN'
    ipr.save()

def _do_create_projects_in_thread(ipr_pk, upload_id, user_id=None):
    """Фоновая обёртка: создаёт проекты для одной формы + управляет флагами и уведомлением."""
    try:
        ipr = IPRVersion.objects.get(pk=ipr_pk)
        upload = UploadedForm.objects.get(pk=upload_id)

        _create_projects_for_one_upload(ipr, upload)

        upload.status = 'projects_created'
        upload.save()
        ipr.is_processing_projects = False
        ipr.save()
        if user_id:
            Notification.objects.create(user_id=user_id, message=f"Проекты по форме успешно созданы (ИПР {ipr.code}).")

    except Exception as e:
        upload = UploadedForm.objects.get(pk=upload_id)
        upload.status = 'error'
        upload.error_log = str(e)
        upload.save()

        ipr = IPRVersion.objects.get(pk=ipr_pk)
        ipr.is_processing_projects = False
        ipr.save()
        if user_id:
            Notification.objects.create(user_id=user_id, message=f"Ошибка создания проектов (ИПР {ipr.code}): {e}")

        print(f"Ошибка в фоновом создании проектов: {e}")
    finally:
        from django.db import connection
        connection.close()


def _get_copy_candidates(src_ipr):
    """Возвращает список UploadedForm оригинала, которые можно копировать."""
    from django.db.models.functions import Cast
    from django.db.models import FloatField
    loaded = UploadedForm.objects.filter(
        ipr_version=src_ipr,
        status__in=['success', 'projects_created']
    ).select_related('reg_form').annotate(
        form_num_float=Cast('reg_form__form_number', output_field=FloatField())
    ).order_by('form_num_float', 'form_year')


    # Актуальные ключи (reg_form_id, form_year) для новой версии
    actual_keys = set()
    for reg_form in RegForm.objects.filter(is_active=True):
        form_years = parse_form_years(
            reg_form.form_year, src_ipr.year_start, src_ipr.year_end, src_ipr.year_disclosure
        )
        for fy in form_years:
            actual_keys.add((reg_form.id, fy))

    candidates = []
    for uf in loaded:
        if (uf.reg_form_id, uf.form_year) in actual_keys:
            # Проверяем, что есть JSON-данные (иначе копировать нечего)
            if UploadedFormRawData.objects.filter(uploaded_form=uf).exists():
                candidates.append(uf)
    return candidates

def _do_copy_projects_in_thread(ipr_pk, upload_ids, user_id=None):
    """Фоновое создание проектов для скопированных форм (последовательно)."""
    try:
        ipr = IPRVersion.objects.get(pk=ipr_pk)
        ipr.is_processing_projects = True
        ipr.save()

        for upload_id in upload_ids:
            try:
                upload = UploadedForm.objects.get(pk=upload_id)
                upload.status = 'creating_projects'
                upload.save()

                _create_projects_for_one_upload(ipr, upload)

                upload.status = 'projects_created'
                upload.save()

            except Exception as e:
                print(f"Ошибка при создании проектов (upload_id={upload_id}): {e}")
                try:
                    upload = UploadedForm.objects.get(pk=upload_id)
                    upload.status = 'error'
                    upload.error_log = str(e)
                    upload.save()
                except Exception:
                    pass

        ipr = IPRVersion.objects.get(pk=ipr_pk)
        ipr.is_processing_projects = False
        ipr.save()

        if user_id:
            Notification.objects.create(
                user_id=user_id,
                message=f"Копия ИПР {ipr.code} готова. Проекты созданы для {len(upload_ids)} форм."
            )

    except Exception as e:
        ipr = IPRVersion.objects.get(pk=ipr_pk)
        ipr.is_processing_projects = False
        ipr.save()
        if user_id:
            Notification.objects.create(
                user_id=user_id,
                message=f"Ошибка создания проектов в копии ИПР {ipr.code}: {e}"
            )
        print(f"Ошибка в _do_copy_projects_in_thread: {e}")
    finally:
        from django.db import connection
        connection.close()

def delete_uploaded_file(request, ipr_pk, upload_id):
    ipr = get_object_or_404(IPRVersion, pk=ipr_pk)
    
    if ipr.status and not ipr.status.allows_project_actions:
        messages.error(request, 'Текущий статус ИПР запрещает удаление данных.')
        return redirect('ipr_upload_list', pk=ipr.pk)
        
    upload = get_object_or_404(UploadedForm, pk=upload_id, ipr_version_id=ipr_pk)
    
    if ipr.is_processing_projects or ipr.is_reconciling:
        messages.warning(request, 'Дождитесь завершения текущей операции с проектами.')
        return redirect('ipr_upload_list', pk=ipr.pk)
        
    file_name = upload.file_name
    ipr.is_processing_projects = True
    upload.status = 'deleting'
    ipr.save()
    upload.save()
    
    t = threading.Thread(target=_do_delete_form_in_thread, args=(ipr_pk, upload_id, file_name, request.user.id))
    t.daemon = True
    t.start()
    
    messages.info(request, f'Запущено удаление формы "{file_name}" в фоновом режиме.')
    return redirect('ipr_upload_list', pk=ipr.pk)

def clear_all_data(request, ipr_pk):
    ipr = get_object_or_404(IPRVersion, pk=ipr_pk)
    
    if ipr.status and not ipr.status.allows_project_actions:
        messages.error(request, 'Текущий статус ИПР запрещает очистку данных.')
        return redirect('ipr_upload_list', pk=ipr.pk)
        
    if ipr.is_processing_projects or ipr.is_reconciling or ipr.is_clearing:
        messages.warning(request, 'Дождитесь завершения текущих операций перед очисткой.')
        return redirect('ipr_upload_list', pk=ipr.pk)

    ipr.is_clearing = True
    ipr.save()

    t = threading.Thread(target=_do_clear_all_in_thread, args=(ipr_pk, request.user.id))
    t.daemon = True
    t.start()

    messages.info(request, 'Запущена очистка данных в фоновом режиме. Вы можете продолжать работу на других вкладках.')
    return redirect('ipr_upload_list', pk=ipr.pk)

def _do_clear_all_in_thread(ipr_pk, user_id=None):
    """Фоновая очистка данных."""
    try:
        ipr = IPRVersion.objects.get(pk=ipr_pk)
        
        # 1. Удаляем результаты сверки
        ReconciliationResult.objects.filter(ipr_version=ipr).delete()
        
        # 2. Удаляем все тяжелые данные форм (JSON)
        UploadedFormRawData.objects.filter(uploaded_form__ipr_version=ipr).delete()
        
        # 3. Удаляем все связи с проектами для этой ИПР
        ProjectFormLink.objects.filter(uploaded_form__ipr_version=ipr).delete()
        
        # 4. Обнуляем все формы (оставляем строки, но сбрасываем статусы)
        UploadedForm.objects.filter(ipr_version=ipr).update(
            status='pending',
            file_name='',
            progress_total=0,
            raw_row_count=0,
            error_log='',
            temp_file_path='',
            is_excluded=False
        )
        
        # 5. Удаляем "осиротевшие" версии проектов
        orphan_versions_qs = ProjectVersion.objects.filter(
            ipr_version=ipr,
            form_links__isnull=True
        )
        affected_project_ids = list(orphan_versions_qs.values_list('project_id', flat=True))
        
        if orphan_versions_qs.exists():
            orphan_versions_qs.delete()
            
        # 6. Удаляем "осиротевшие" мастер-проекты
        if affected_project_ids:
            orphan_projects_qs = Project.objects.filter(
                id__in=affected_project_ids,
                versions__isnull=True
            )
            if orphan_projects_qs.exists():
                orphan_projects_qs.delete()
                
        # 7. Сбрасываем статусы
        ipr.reconciliation_status = 'NOT_RUN'
        ipr.is_clearing = False
        ipr.save()
        
        if user_id:
            Notification.objects.create(user_id=user_id, message=f"Очистка данных завершена (ИПР {ipr.code}).")
        
    except Exception as e:
        ipr = IPRVersion.objects.get(pk=ipr_pk)
        ipr.is_clearing = False
        ipr.save()
        if user_id:
            Notification.objects.create(user_id=user_id, message=f"Ошибка очистки данных (ИПР {ipr.code}).")
        print(f"Ошибка при фоновой очистке данных: {e}")
    finally:
        connection.close()


def _do_delete_form_in_thread(ipr_pk, upload_id, file_name, user_id=None):
    deleted_ok = False
    try:
        upload = UploadedForm.objects.get(pk=upload_id)
        
        # 1. Удаляем тяжелые данные формы (JSON)
        UploadedFormRawData.objects.filter(uploaded_form=upload).delete()
        
        # 2. Удаляем связи с проектами (чтобы они стали "сиротами" и очистились)
        ProjectFormLink.objects.filter(uploaded_form=upload).delete()
        
        # 3. ОБНУЛЯЕМ форму, но НЕ УДАЛЯЕМ её!
        upload.status = 'pending'
        upload.file_name = ''
        upload.progress_total = 0
        upload.raw_row_count = 0
        upload.error_log = ''
        upload.save()
        
        # 4. Очищаем старые результаты сверки
        ReconciliationResult.objects.filter(ipr_version_id=ipr_pk).delete()
        
        # 5. Запускаем "сборщик мусора" для проектов и версий
        orphan_versions_qs = ProjectVersion.objects.filter(
            ipr_version_id=ipr_pk,
            form_links__isnull=True
        )
        affected_project_ids = list(orphan_versions_qs.values_list('project_id', flat=True))
        
        if orphan_versions_qs.exists():
            orphan_versions_qs.delete()
        
        if affected_project_ids:
            orphan_projects_qs = Project.objects.filter(
                id__in=affected_project_ids, 
                versions__isnull=True
            )
            if orphan_projects_qs.exists():
                orphan_projects_qs.delete()
        
        deleted_ok = True
                
    except Exception as e:
        print(f"Ошибка при удалении данных формы в фоне: {e}")
    finally:
        ipr = IPRVersion.objects.get(pk=ipr_pk)
        ipr.is_processing_projects = False
        ipr.reconciliation_status = 'NOT_RUN'
        ipr.save()
        
        if user_id:
            if deleted_ok:
                Notification.objects.create(user_id=user_id, message=f"Форма «{file_name}» удалена (ИПР {ipr.code}).")
            else:
                Notification.objects.create(user_id=user_id, message=f"Ошибка удаления формы «{file_name}» (ИПР {ipr.code}).")
        
        from django.db import connection
        connection.close()


from collections import defaultdict
  
def reconcile_projects(request, ipr_pk):
    """Запускает расчет сверки в фоновом режиме с предварительной проверкой."""
    ipr = get_object_or_404(IPRVersion, pk=ipr_pk)
    
    if ipr.is_reconciling:
        messages.warning(request, 'Расчет уже выполняется. Пожалуйста, подождите.')
        return redirect('ipr_upload_list', pk=ipr.pk)

    if ipr.is_deleting:
        messages.warning(request, 'Версия ИПР сейчас удаляется. Сверка недоступна.')
        return redirect('ipr_upload_list', pk=ipr.pk)

    # --- ПРОВЕРКИ ПЕРЕД ЗАПУСКОМ ---
    main_form = UploadedForm.objects.filter(ipr_version=ipr, reg_form__is_main=True).first()
    
    if not main_form:
        messages.error(request, 'Ошибка: Основная форма (Форма 2) не найдена в перечне. Проверьте настройки справочника форм.')
        return redirect('ipr_upload_list', pk=ipr.pk)
        
    if main_form.status == 'pending':
        messages.error(request, 'Ошибка: Основная форма (Форма 2) не загружена. Загрузите файл.')
        return redirect('ipr_upload_list', pk=ipr.pk)
        
    if main_form.status == 'error':
        messages.error(request, 'Ошибка: Основная форма (Форма 2) содержит ошибки. Удалите её и загрузите заново.')
        return redirect('ipr_upload_list', pk=ipr.pk)
        
    if not main_form.project_links.exists():
        messages.error(request, 'Ошибка: По основной форме (Форма 2) не созданы проекты. Нажмите на иконку «Создать проекты» (📦) в строке Формы 2.')
        return redirect('ipr_upload_list', pk=ipr.pk)

    # --- ВСЕ ПРОВЕРКИ ПРОЙДЕНЫ, ЗАПУСКАЕМ ---
    ipr.is_reconciling = True
    ipr.save()

    t = threading.Thread(target=_do_reconcile_in_thread, args=(ipr_pk, request.user.id))
    t.daemon = True
    t.start()

    messages.info(request, 'Запущен расчет сверки в фоновом режиме. Вы можете продолжать работу на других вкладках.')
    return redirect('ipr_upload_list', pk=ipr.pk)

def _do_reconcile_in_thread(ipr_pk, user_id=None):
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
        
        if user_id:
            Notification.objects.create(user_id=user_id, message=f"Расчет сверки завершён (ИПР {ipr.code}).")

    except Exception as e:
        ipr = IPRVersion.objects.get(pk=ipr_pk)
        ipr.is_reconciling = False
        ipr.reconciliation_status = 'NOT_RUN'
        ipr.save()
        if user_id:
            Notification.objects.create(user_id=user_id, message=f"Ошибка расчета сверки (ИПР {ipr.code}): {e}")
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



@login_required
def profile_view(request):
    """Страница профиля пользователя."""
    if request.method == 'POST':
        form = UserProfileForm(request.POST, instance=request.user)
        if form.is_valid():
            form.save()
            messages.success(request, 'Профиль обновлён.')
            return redirect('profile')
    else:
        form = UserProfileForm(instance=request.user)
    
    return render(request, 'core/profile.html', {'form': form})

from django.http import JsonResponse
from django.views.decorators.http import require_GET, require_POST

@require_GET
def api_get_notifications(request):
    """Возвращает непрочитанные уведомления текущего пользователя."""
    if not request.user.is_authenticated:
        return JsonResponse({'error': 'unauthorized'}, status=401)
    notifs = Notification.objects.filter(user=request.user, is_read=False).order_by('created_at')
    data = [{'id': n.id, 'message': n.message, 'created_at': n.created_at.strftime('%H:%M:%S')} for n in notifs]
    return JsonResponse({'notifications': data})

@require_POST
def api_mark_notifications_read(request):
    """Помечает уведомления как прочитанные по списку id."""
    if not request.user.is_authenticated:
        return JsonResponse({'error': 'unauthorized'}, status=401)
    import json
    try:
        body = json.loads(request.body)
        ids = body.get('ids', [])
    except Exception:
        ids = []
    if ids:
        Notification.objects.filter(user=request.user, id__in=ids).update(is_read=True)
    return JsonResponse({'status': 'ok'})