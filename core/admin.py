from django.contrib import admin
from .models import (
    TSO, SubjectRF, Status, RegForm, HierarchyNode,
    IPRVersion, Project, ProjectVersion,
    UploadedForm, InterpretedData, UnifiedProjectData, # <-- Добавили новые модели для импорта
)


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
    list_display = ('entity_type', 'code', 'name')
    list_filter = ('entity_type',)


@admin.register(RegForm)
class RegFormAdmin(admin.ModelAdmin):
    list_display = (
        'doc_type', 'form_number', 'sheet_name', 'name',
        'form_type', 'hierarchy_node', 'by_year', 'is_active', 'year_offsets',
    )
    list_filter = ('doc_type', 'form_type', 'by_year', 'is_active')
    search_fields = ('name', 'form_number', 'sheet_name')
    
    fieldsets = (
        ('Основная информация', {
            'fields': ('doc_type', 'form_number', 'sheet_name', 'name')
        }),
        ('Настройки раскрытия данных', {
            'fields': ('form_type', 'hierarchy_node', 'by_year', 'year_offsets'),
            'description': 'Укажите тип формы, ветку иерархии и годы для загрузки (через запятую или ALL).'
        }),
        ('Статус', {
            'fields': ('is_active',)
        }),
    )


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

@admin.register(UploadedForm)
class UploadedFormAdmin(admin.ModelAdmin):
    list_display = ('ipr_version', 'reg_form', 'disclosure_year', 'file_name', 'status', 'uploaded_at')
    list_filter = ('status', 'ipr_version', 'reg_form')


@admin.register(InterpretedData)
class InterpretedDataAdmin(admin.ModelAdmin):
    list_display = ('uploaded_form', 'project', 'is_valid')


@admin.register(UnifiedProjectData)
class UnifiedProjectDataAdmin(admin.ModelAdmin):
    list_display = ('project_version', 'updated_at')