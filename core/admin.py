from django.contrib import admin
from .models import (
    TSO, SubjectRF, Status, RegForm, HierarchyNode,
    IPRVersion, Project, ProjectVersion,
    UploadedForm, UploadedFormRawData, 
    InterpretedData, UnifiedProjectData, # <-- Добавили новые модели для импорта
    ProjectFormLink, ReconciliationResult,
    Notification
)

from django.db.models import FloatField, F, Value, Case, When
from django.db.models.functions import Cast

import openpyxl
from django.http import HttpResponse
from openpyxl.utils import get_column_letter

@admin.register(TSO)
class TSOAdmin(admin.ModelAdmin):
    list_display = ('short_name', 'full_name', 'abbreviation')
    search_fields = ('short_name', 'full_name', 'abbreviation')


@admin.register(SubjectRF)
class SubjectRFAdmin(admin.ModelAdmin):
    list_display = ('code', 'name')
    search_fields = ('name',)

@admin.register(Status)
class StatusAdmin(admin.ModelAdmin):
    list_display = ('entity_type', 'code', 'name', 'regenerate_forms', 'allows_project_actions')
    list_filter = ('entity_type', 'allows_project_actions')
    list_editable = ('regenerate_forms', 'allows_project_actions') # Позволяет менять галочки прямо в списке


@admin.register(RegForm)
class RegFormAdmin(admin.ModelAdmin):
    list_display = (
        'doc_type', 'form_number_sorted', 'name', 
        'form_type', 'form_year', 'by_year_inside', 
        'is_active', 'is_main'
    )
    list_filter = ('doc_type', 'form_type', 'is_active', 'is_main', 'form_year')
    search_fields = ('name', 'form_number')
    # Позволяет удобно выбирать несколько узлов через стрелочки (ManyToMany)
    filter_horizontal = ('hierarchy_nodes',)

    # ВОТ ЭТОТ МЕТОД ДЛЯ ЧИСЛОВОЙ СОРТИРОВКИ:
    def get_queryset(self, request):
        qs = super().get_queryset(request)
        return qs.annotate(
            form_num_val=Case(
                # Если номер формы пустой (паспорта), ставим NULL
                When(form_number='', then=Value(None)),
                # Иначе превращаем текст в число
                default=Cast('form_number', output_field=FloatField())
            )
        ).order_by(F('form_num_val').asc(nulls_last=True)) # Ставим пустые (паспорта) в конец

    def form_number_sorted(self, obj):
        return obj.form_number
        
    form_number_sorted.admin_order_field = 'form_num_val'
    form_number_sorted.short_description = "Номер формы"

@admin.register(HierarchyNode)
class HierarchyNodeAdmin(admin.ModelAdmin):
    list_display = (
        'code', 'name', 'parent', 'level',
        'project_assign_level', 'order',
    )
    list_filter = ('level', 'project_assign_level')
    search_fields = ('code', 'name')
    ordering = ['order', 'code']

@admin.register(IPRVersion)
class IPRVersionAdmin(admin.ModelAdmin):
    list_display = (
        'code', 'tso', 'subject_rf', 'year_disclosure',
        'version_number', 'is_approved', 'status',
        'created_by', 'is_deleting',          # <-- добавили
    )
    list_filter = ('is_approved', 'year_disclosure', 'status', 'tso',
                   'created_by', 'is_deleting')   # <-- добавили
    search_fields = ('code', 'tso__short_name', 'subject_rf__name')
    readonly_fields = ('code', 'version_number', 'created_at', 'updated_at')
    ordering = ('-year_disclosure', '-version_number')

    def save_model(self, request, obj, form, change):
        if not obj.created_by:
            obj.created_by = request.user
        super().save_model(request, obj, form, change)


@admin.register(Project)
class ProjectAdmin(admin.ModelAdmin):
    list_display = ('project_code', 'tso', 'subject_rf', 'created_at')
    list_filter = ('tso', 'subject_rf')
    search_fields = ('project_code',)


@admin.register(ProjectVersion)
class ProjectVersionAdmin(admin.ModelAdmin):
    list_display = ('code', 'project', 'ipr_version', 'version_number', 'created_at')
    list_filter = ('ipr_version',)
    search_fields = ('code', 'project__project_code')

# --- Админки для таблиц импорта (Этап 2) ---
from django.db.models.functions import Cast
from django.db.models import FloatField

@admin.register(UploadedForm)
class UploadedFormAdmin(admin.ModelAdmin):
    list_display = ('ipr_version', 'reg_form', 'form_year', 'status', 'is_excluded')
    list_filter = ('status', 'is_excluded', 'reg_form')
    
    # ВОТ ИСПРАВЛЕННЫЙ МЕТОД ДЛЯ СОРТИРОВКИ:
    def get_queryset(self, request):
        qs = super().get_queryset(request)
        return qs.annotate(
            # Используем reg_form__form_number, так как это поле в связанной таблице
            form_num_val=Cast('reg_form__form_number', output_field=FloatField())
        ).order_by('form_num_val', 'form_year')

@admin.register(InterpretedData)
class InterpretedDataAdmin(admin.ModelAdmin):
    list_display = ('uploaded_form', 'project', 'is_valid')

@admin.register(UnifiedProjectData)
class UnifiedProjectDataAdmin(admin.ModelAdmin):
    list_display = ('project_version', 'updated_at')

@admin.register(ProjectFormLink)
class ProjectFormLinkAdmin(admin.ModelAdmin):
    
    actions = ['export_to_excel']
    # Какие столбцы показывать в общем списке
    list_display = (
        'get_project_code', 
        'get_ipr_code', 
        'get_form_name', 
        'hierarchy_node', 
        'created_at'
    )
    
    # Фильтры справа
    list_filter = (
        'uploaded_form__ipr_version',
        'uploaded_form__reg_form',
    )
    
    # Поиск по коду проекта и коду ИПР
    search_fields = (
        'project_version__project__project_code',
        'uploaded_form__ipr_version__code',
    )
    
    # Делаем поля только для чтения (чтобы случайно не сломать связи)
    readonly_fields = ('created_at',)

    # --- Вспомогательные методы для красивого отображения связей ---
    @admin.display(description='Код проекта')
    def get_project_code(self, obj):
        return obj.project_version.project.project_code

    @admin.display(description='Версия проекта')
    def get_project_version(self, obj):
        return obj.project_version.code

    @admin.display(description='Версия ИПР')
    def get_ipr_code(self, obj):
        return obj.uploaded_form.ipr_version.code

    @admin.display(description='Форма')
    def get_form_name(self, obj):
        return f"{obj.uploaded_form.reg_form.name} (год: {obj.uploaded_form.form_year})"   

    @admin.action(description='Выгрузить в Excel (xlsx)')
    def export_to_excel(self, request, queryset):
        # 1. Создаем книгу Excel
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Связи проектов и форм"

        # 2. Записываем заголовки
        headers = [
            'Код проекта', 
            'Версия проекта', 
            'Код версии ИПР', 
            'Форма', 
            'Год формы', 
            'Узел иерархии', 
            'Дата создания'
        ]
        ws.append(headers)

        # 3. Записываем данные
        for obj in queryset:
            ws.append([
                obj.project_version.project.project_code,
                obj.project_version.code,
                obj.uploaded_form.ipr_version.code,
                obj.uploaded_form.reg_form.name,
                obj.uploaded_form.form_year if obj.uploaded_form.form_year else '-',
                obj.hierarchy_node.code if obj.hierarchy_node else '-',
                obj.created_at.strftime('%Y-%m-%d %H:%M') if obj.created_at else '-'
            ])

        # 4. Настраиваем ширину столбцов (чтобы текст не слипался)
        for col_num, header in enumerate(headers, 1):
            col_letter = get_column_letter(col_num)
            ws.column_dimensions[col_letter].width = 25  # Примерная ширина

        # 5. Формируем ответ для скачивания
        response = HttpResponse(
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        response['Content-Disposition'] = 'attachment; filename="Связи_проектов_и_форм.xlsx"'
        wb.save(response)
        
        return response    

    @admin.register(ReconciliationResult)
    class ReconciliationResultAdmin(admin.ModelAdmin):
        list_display = ('project', 'hierarchy_code', 'overall_status', 'error_notes', 'created_at')
        list_filter = ('overall_status', 'ipr_version')
        search_fields = ('project__project_code', 'hierarchy_code')
        readonly_fields = ('created_at',)


    @admin.register(UploadedFormRawData)
    class UploadedFormRawDataAdmin(admin.ModelAdmin):
        list_display = ('get_ipr', 'get_form_name', 'get_file_name', 'get_year')
        list_filter = ('uploaded_form__ipr_version', 'uploaded_form__reg_form')
        search_fields = ('uploaded_form__ipr_version__code', 'uploaded_form__file_name', 'uploaded_form__reg_form__name')
        readonly_fields = ('uploaded_form', 'data')

        @admin.display(description='Версия ИПР')
        def get_ipr(self, obj):
            if obj.uploaded_form and obj.uploaded_form.ipr_version:
                return obj.uploaded_form.ipr_version.code
            return '—'

        @admin.display(description='Форма')
        def get_form_name(self, obj):
            return obj.uploaded_form.reg_form.name if obj.uploaded_form.reg_form else '—'

        @admin.display(description='Файл')
        def get_file_name(self, obj):
            return obj.uploaded_form.file_name or '—'

        @admin.display(description='Год формы')
        def get_year(self, obj):
            return obj.uploaded_form.form_year or '—'   

@admin.register(Notification)
class NotificationAdmin(admin.ModelAdmin):
    list_display = ('user', 'message', 'created_at', 'is_read')
    list_filter = ('is_read', 'user')
    search_fields = ('message', 'user__username')