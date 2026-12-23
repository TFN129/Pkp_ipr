import urllib.parse
from datetime import datetime, date

import openpyxl
from django.http import HttpResponse
from django.contrib import admin
from openpyxl.utils import get_column_letter


class ExportToExcelMixin:
    """
    Универсальная выгрузка queryset в Excel (xlsx) для ModelAdmin.

    Использование:
        class MyAdmin(ExportToExcelMixin, admin.ModelAdmin):
            ...
    Колонки по умолчанию берутся из `list_display`.
    Можно переопределить:
        export_columns = ['code', 'name', 'my_method']  # явный список
        export_filename_prefix = "Настройки_форм"        # имя файла
    """
class ExportToExcelMixin:
    """
    Универсальная выгрузка queryset в Excel (xlsx) для ModelAdmin.
    ...
    """

    actions = ['export_to_excel']
    export_columns = None
    export_filename_prefix = None    

    # ---------- Колонки ----------

    def get_export_columns(self, request):
        if self.export_columns is not None:
            return list(self.export_columns)
        return list(self.get_list_display(request))

    def get_export_header(self, field_name, request):
        """Заголовок колонки."""
        method = getattr(self, field_name, None)
        if callable(method):
            return (
                getattr(method, 'short_description', None)
                or getattr(method, 'description', None)
                or field_name
            )
        try:
            field = self.model._meta.get_field(field_name)
            return str(field.verbose_name) if field.verbose_name else field_name
        except Exception:
            return field_name

    def get_export_value(self, obj, field_name):
        """Значение ячейки для колонки."""
        # 1) Кастомный метод админки (callable)
        method = getattr(self, field_name, None)
        if callable(method):
            value = method(obj)
            return self._stringify(value)

        # 2) Поле модели
        try:
            field = self.model._meta.get_field(field_name)
        except Exception:
            field = None

        if field is not None:
            value = getattr(obj, field_name, None)
            # M2M
            if getattr(field, 'many_to_many', False):
                if value is None:
                    return ''
                return ', '.join(str(x) for x in value.all())
            # Поле с choices — берём display
            if getattr(field, 'choices', None):
                display = getattr(obj, f'get_{field_name}_display', None)
                if callable(display):
                    value = display()
                    return self._stringify(value)
            return self._stringify(value)

        # 3) Фолбэк — просто атрибут
        value = getattr(obj, field_name, None)
        return self._stringify(value)

    @staticmethod
    def _stringify(value):
        if value is None:
            return ''
        if isinstance(value, datetime):
            return value.strftime('%d.%m.%Y %H:%M')
        if isinstance(value, date):
            return value.strftime('%d.%m.%Y')
        if isinstance(value, bool):
            return 'Да' if value else 'Нет'
        return str(value)

    # ---------- Action ----------

    @admin.action(description='Выгрузить в Excel (xlsx)')
    def export_to_excel(self, request, queryset):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = (str(self.model._meta.verbose_name_plural) or 'Экспорт')[:31]

        cols = self.get_export_columns(request)
        headers = [self.get_export_header(c, request) for c in cols]
        ws.append(headers)

        for obj in queryset:
            ws.append([self.get_export_value(obj, c) for c in cols])

        for idx, _ in enumerate(headers, 1):
            ws.column_dimensions[get_column_letter(idx)].width = 25

        prefix = (
            self.export_filename_prefix
            or str(self.model._meta.verbose_name_plural)
            or self.model._meta.model_name
        ).replace(' ', '_')
        timestamp = datetime.now().strftime('%Y%m%d-%H%M%S')
        file_name = f"{prefix}_{timestamp}.xlsx"
        encoded = urllib.parse.quote(file_name)

        response = HttpResponse(
            content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        response['Content-Disposition'] = f"attachment; filename*=UTF-8''{encoded}"
        wb.save(response)
        return response

