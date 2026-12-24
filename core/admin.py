from django.contrib import admin
from django import forms
from django.db import models
from django.db.models import FloatField, F, Value, Case, When
from django.db.models.functions import Cast

from .models import (
    TSO, SubjectRF, Status, RegForm, HierarchyNode,
    IPRVersion, Project, ProjectVersion,
    UploadedForm, UploadedFormRawData,
    InterpretedData, UnifiedProjectData,
    ProjectFormLink, ReconciliationResult, Notification,
)
from .admin_mixins import ExportToExcelMixin

# ---------- Справочники ----------

@admin.register(TSO)
class TSOAdmin(ExportToExcelMixin, admin.ModelAdmin):
    list_display = ('short_name', 'full_name', 'abbreviation')
    search_fields = ('short_name', 'full_name', 'abbreviation')


@admin.register(SubjectRF)
class SubjectRFAdmin(ExportToExcelMixin, admin.ModelAdmin):
    list_display = ('code', 'name')
    search_fields = ('name',)


@admin.register(Status)
class StatusAdmin(ExportToExcelMixin, admin.ModelAdmin):
    list_display = ('entity_type', 'code', 'name', 'regenerate_forms', 'allows_project_actions')
    list_filter = ('entity_type', 'allows_project_actions')
    list_editable = ('regenerate_forms', 'allows_project_actions')

@admin.register(RegForm)
class RegFormAdmin(ExportToExcelMixin, admin.ModelAdmin):
    list_display = (
        'doc_type', 'form_number_sorted', 'sheet_name', 'name',
        'form_type', 'form_year', 'by_year_inside',
        'is_active', 'is_main', 'allow_duplicate_projects',
        'is_multisheet', 'is_sheet_main', 'reconciliation_check',
        'get_hierarchy_codes',
    )
    list_filter = ('doc_type', 'form_type', 'is_active', 'is_main',
                   'form_year', 'allow_duplicate_projects',
                   'is_multisheet', 'is_sheet_main', 'reconciliation_check')

    search_fields = ('name', 'form_number', 'sheet_name')
    filter_horizontal = ('hierarchy_nodes',)
    export_filename_prefix = "Настройки_форм"

    def get_queryset(self, request):
        qs = super().get_queryset(request)
        return qs.annotate(
            form_num_val=Case(
                When(form_number='', then=Value(None)),
                default=Cast('form_number', output_field=FloatField()),
            )
        ).order_by(F('form_num_val').asc(nulls_last=True), 'sheet_name')

    def form_number_sorted(self, obj):
        return obj.form_number

    form_number_sorted.admin_order_field = 'form_num_val'
    form_number_sorted.short_description = "Номер формы"

    @admin.display(description='Узлы иерархии')
    def get_hierarchy_codes(self, obj):
        return ', '.join(
            n.code for n in obj.hierarchy_nodes.order_by('sort_key')
        )


class HierarchyNodeAdminForm(forms.ModelForm):
    class Meta:
        model = HierarchyNode
        fields = '__all__'
        widgets = {
            'code': forms.TextInput(attrs={'size': 20}),
            'name': forms.Textarea(attrs={'rows': 3, 'cols': 100}),
            'short_name': forms.TextInput(attrs={'size': 70}),
            'level': forms.NumberInput(attrs={'min': 1, 'max': 5, 'style': 'width: 80px;'}),
            'project_assign_level': forms.NumberInput(attrs={'min': 0, 'max': 4, 'style': 'width: 80px;'}),
        }


@admin.register(HierarchyNode)
class HierarchyNodeAdmin(ExportToExcelMixin, admin.ModelAdmin):
    form = HierarchyNodeAdminForm
    list_display = (
        'code', 'name', 'short_name', 'parent', 'level',
        'project_assign_level', 'sort_key',
    )
    list_filter = ('level', 'project_assign_level')
    search_fields = ('code', 'name', 'short_name')
    ordering = ['sort_key']
    readonly_fields = ('sort_key',)
    autocomplete_fields = ('parent',)


# ---------- Транзакционные ----------

@admin.register(IPRVersion)
class IPRVersionAdmin(ExportToExcelMixin, admin.ModelAdmin):
    list_display = (
        'code', 'tso', 'subject_rf', 'year_disclosure',
        'version_number', 'is_approved', 'status',
        'created_by', 'is_deleting',
    )
    list_filter = ('is_approved', 'year_disclosure', 'status', 'tso',
                   'created_by', 'is_deleting')
    search_fields = ('code', 'tso__short_name', 'subject_rf__name')
    readonly_fields = ('code', 'version_number', 'created_at', 'updated_at')
    ordering = ('-year_disclosure', '-version_number')

    def save_model(self, request, obj, form, change):
        if not obj.created_by:
            obj.created_by = request.user
        super().save_model(request, obj, form, change)


@admin.register(Project)
class ProjectAdmin(ExportToExcelMixin, admin.ModelAdmin):
    list_display = ('project_code', 'get_subject_code', 'get_tso_short', 'created_at')
    list_filter = ('tso', 'subject_rf')
    search_fields = ('project_code', 'subject_rf__code', 'tso__short_name')

    @admin.display(description='Субъект РФ', ordering='subject_rf__code')
    def get_subject_code(self, obj):
        return obj.subject_rf.code

    @admin.display(description='ТСО', ordering='tso__short_name')
    def get_tso_short(self, obj):
        return obj.tso.short_name


@admin.register(ProjectVersion)
class ProjectVersionAdmin(ExportToExcelMixin, admin.ModelAdmin):
    show_full_result_count = False
    ordering = ('-id',)
    list_select_related = ('project__tso', 'project__subject_rf', 'ipr_version')
    list_display = (
        'code', 'get_project_code', 'get_subject_code', 'get_tso_short',
        'ipr_version', 'version_number', 'created_at',
    )
    list_filter = ('ipr_version', 'project__subject_rf', 'project__tso')
    search_fields = (
        'code', 'project__project_code', 'project__subject_rf__code', 'project__tso__short_name',
    )
    autocomplete_fields = ('project',)

    @admin.display(description='Код проекта', ordering='project__project_code')
    def get_project_code(self, obj):
        return obj.project.project_code

    @admin.display(description='Субъект РФ', ordering='project__subject_rf__code')
    def get_subject_code(self, obj):
        return obj.project.subject_rf.code

    @admin.display(description='ТСО', ordering='project__tso__short_name')
    def get_tso_short(self, obj):
        return obj.project.tso.short_name


# ---------- Импорт ----------

@admin.register(UploadedForm)
class UploadedFormAdmin(ExportToExcelMixin, admin.ModelAdmin):
    list_display = ('ipr_version', 'reg_form', 'form_year', 'status', 'is_excluded')
    list_filter = ('status', 'is_excluded', 'reg_form')
    search_fields = ('reg_form__name', 'reg_form__form_number', 'file_name', 'ipr_version__code')

    def get_queryset(self, request):
        qs = super().get_queryset(request)
        return qs.annotate(
            form_num_val=Case(
                When(reg_form__form_number='', then=Value(None)),
                When(reg_form__form_number__isnull=True, then=Value(None)),
                default=Cast('reg_form__form_number', output_field=FloatField()),
            )
        ).order_by(F('form_num_val').asc(nulls_last=True), 'form_year')


@admin.register(InterpretedData)
class InterpretedDataAdmin(ExportToExcelMixin, admin.ModelAdmin):
    list_display = ('uploaded_form', 'project', 'is_valid')


@admin.register(UnifiedProjectData)
class UnifiedProjectDataAdmin(ExportToExcelMixin, admin.ModelAdmin):
    list_display = ('project_version', 'updated_at')


@admin.register(ProjectFormLink)
class ProjectFormLinkAdmin(ExportToExcelMixin, admin.ModelAdmin):
    show_full_result_count = False
    ordering = ('-id',)
    list_select_related = (
        'project_version__project__tso',
        'project_version__project__subject_rf',
        'uploaded_form__ipr_version',
        'uploaded_form__reg_form',
        'hierarchy_node',
    )
    list_display = (
        'get_project_version_code',
        'get_project_code',
        'get_ipr_code',
        'get_form_number',
        'get_form_year',
        'get_form_sheet',
        'hierarchy_node',
        'created_at',
    )
    list_filter = (
        'uploaded_form__ipr_version',
        'uploaded_form__reg_form',
        'uploaded_form__form_year',
    )
    search_fields = (
        'project_version__code',
        'project_version__project__project_code',
        'uploaded_form__ipr_version__code',
        'uploaded_form__reg_form__form_number',
        'uploaded_form__form_year',
        'uploaded_form__reg_form__sheet_name',
    )
    readonly_fields = ('created_at',)
    autocomplete_fields = ('project_version', 'uploaded_form', 'hierarchy_node')

    @admin.display(description='Код версии проекта', ordering='project_version__code')
    def get_project_version_code(self, obj):
        return obj.project_version.code

    @admin.display(description='Код проекта', ordering='project_version__project__project_code')
    def get_project_code(self, obj):
        return obj.project_version.project.project_code

    @admin.display(description='Код ИПР', ordering='uploaded_form__ipr_version__code')
    def get_ipr_code(self, obj):
        return obj.uploaded_form.ipr_version.code

    @admin.display(description='Форма', ordering='uploaded_form__reg_form__form_number')
    def get_form_number(self, obj):
        return obj.uploaded_form.reg_form.form_number or '—'

    @admin.display(description='На год', ordering='uploaded_form__form_year')
    def get_form_year(self, obj):
        fy = obj.uploaded_form.form_year
        return fy if fy is not None else '—'

    @admin.display(description='Лист', ordering='uploaded_form__reg_form__sheet_name')
    def get_form_sheet(self, obj):
        return obj.uploaded_form.reg_form.sheet_name or '—'


@admin.register(ReconciliationResult)
class ReconciliationResultAdmin(ExportToExcelMixin, admin.ModelAdmin):
    show_full_result_count = False
    ordering = ('-id',)
    list_display = ('project', 'hierarchy_code', 'overall_status', 'error_notes', 'created_at')
    list_filter = ('overall_status', 'ipr_version')
    search_fields = ('project__project_code', 'hierarchy_code')
    readonly_fields = ('created_at',)
    autocomplete_fields = ('project',)


@admin.register(UploadedFormRawData)
class UploadedFormRawDataAdmin(ExportToExcelMixin, admin.ModelAdmin):
    list_display = ('get_ipr', 'get_form_name', 'get_file_name', 'get_year')
    list_filter = ('uploaded_form__ipr_version', 'uploaded_form__reg_form')
    search_fields = ('uploaded_form__ipr_version__code',
                     'uploaded_form__file_name',
                     'uploaded_form__reg_form__name')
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
class NotificationAdmin(ExportToExcelMixin, admin.ModelAdmin):
    list_display = ('user', 'message', 'created_at', 'is_read')
    list_filter = ('is_read', 'user')
    search_fields = ('message', 'user__username')