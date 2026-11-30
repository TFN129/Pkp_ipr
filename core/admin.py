from django.contrib import admin
from .models import (
    TSO, SubjectRF, Status, RegForm, HierarchyNode,
    IPRVersion, Project, ProjectVersion,
    UploadedForm, InterpretedData, UnifiedProjectData, # <-- Добавили новые модели для импорта
)

from django.db.models import FloatField, F, Value, Case, When
from django.db.models.functions import Cast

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
    list_display = ('entity_type', 'code', 'name','regenerate_forms')
    list_filter = ('entity_type',)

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
    )
    list_filter = ('is_approved', 'year_disclosure', 'status', 'tso')
    search_fields = ('code', 'tso__short_name', 'subject_rf__name')
    readonly_fields = ('code', 'version_number', 'created_at', 'updated_at')
    ordering = ('-year_disclosure', '-version_number')


@admin.register(Project)
class ProjectAdmin(admin.ModelAdmin):
    list_display = ('project_code', 'tso', 'subject_rf', 'created_at')
    list_filter = ('tso', 'subject_rf')
    search_fields = ('project_code',)


@admin.register(ProjectVersion)
class ProjectVersionAdmin(admin.ModelAdmin):
    list_display = (
        'code', 'name', 'ipr_version',
        'hierarchy_code', 'hierarchy_node',
        'stage', 'year_start', 'year_end',
    )
    list_filter = ('stage', 'ipr_version', 'hierarchy_node')
    search_fields = ('code', 'name', 'project__project_code', 'hierarchy_code')
    readonly_fields = ('code', 'version_number', 'created_at', 'updated_at')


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