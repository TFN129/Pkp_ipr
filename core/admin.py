from django.contrib import admin

from .models import (
    TSO, SubjectRF, Status, RegForm, HierarchyNode,
    IPRVersion, Project, ProjectVersion,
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
        'form_type', 'hierarchy_node', 'by_year', 'is_active', # <-- Добавили
    )
    list_filter = ('doc_type', 'form_type', 'by_year', 'is_active') # <-- Добавили
    
    fieldsets = (
        ('Основная информация', {
            'fields': ('doc_type', 'form_number', 'sheet_name', 'name')
        }),
        ('Настройки раскрытия данных', {
            'fields': ('form_type', 'hierarchy_node', 'by_year'),
            'description': 'Укажите тип формы и, при необходимости, ветку иерархии.'
        }),
        ('Статус', { # <-- Новая группа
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
    list_display = ('project_code', 'tso', 'created_at')
    list_filter = ('tso',)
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