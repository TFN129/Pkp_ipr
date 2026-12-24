from django.db import models
from django.contrib.auth.models import User

class TSO(models.Model):
    short_name = models.CharField(max_length=50, verbose_name="Краткое наименование")
    full_name = models.CharField(max_length=250, verbose_name="Полное наименование")
    abbreviation = models.CharField(max_length=3, unique=True, verbose_name="Аббревиатура для кода ИПР")
    egru = models.CharField(max_length=20, blank=True, verbose_name="ЕГРН")
    contact_person = models.CharField(max_length=150, blank=True, verbose_name="Контактное лицо")
    phone = models.CharField(max_length=30, blank=True, verbose_name="Телефон")
    email = models.CharField(max_length=50, blank=True, verbose_name="E-mail")
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        verbose_name = "ТСО"
        verbose_name_plural = "ТСО"
        ordering = ['short_name']

    def __str__(self):
        return self.short_name


class SubjectRF(models.Model):
    code = models.IntegerField(unique=True, verbose_name="Код субъекта")
    name = models.CharField(max_length=150, verbose_name="Наименование")

    class Meta:
        verbose_name = "Субъект РФ"
        verbose_name_plural = "Субъекты РФ"
        ordering = ['code']

    def __str__(self):
        return f"{self.code:02d} — {self.name}"

class Status(models.Model):
    entity_type = models.CharField(max_length=30, verbose_name="Тип объекта")
    code = models.CharField(max_length=2, verbose_name="Код")
    name = models.CharField(max_length=50, verbose_name="Наименование")
    # НОВОЕ ПОЛЕ:
    regenerate_forms = models.BooleanField(
        default=True, 
        verbose_name="Перегенерация перечня форм",
        help_text="Если стоит галочка, при открытии вкладки перечень форм будет пересобираться по актуальным настройкам справочника."
    )
    allows_project_actions = models.BooleanField(
        default=True, 
        verbose_name="Разрешает действия с проектами",
        help_text="Если снять галочку, нельзя будет загружать формы, создавать/удалять проекты и очищать данные. Интерпретация останется доступной."
    )

    class Meta:
        verbose_name = "Статус"
        verbose_name_plural = "Статусы"
        ordering = ['entity_type', 'code']
        unique_together = ['entity_type', 'code']

    def __str__(self):
        return f"{self.entity_type}: {self.name}"


class RegForm(models.Model):
    DOC_TYPES = [('form', 'Регламентная форма'), ('passport', 'Паспорт')]
    
    FORM_TYPE_CHOICES = [
        ('all_projects', 'С проектами (содержит все проекты)'),
        ('branch_projects', 'С проектами (ограничена веткой иерархии)'),
        ('partial', 'Содержит проекты (отдельные проекты)'),
        ('no_projects', 'Без проектов (модель данных ИПР)'),
    ]
    
    # ИЗМЕНЕНО: убрали choices, чтобы можно было комбинировать значения (например, ALL,-1)
        # ИЗМЕНЕНО: убрали choices, чтобы можно было комбинировать значения (например, ALL,-1)
    by_year_inside = models.CharField(
        max_length=50, blank=True, 
        verbose_name="Раскрывается по годам внутри формы",
        help_text="Примеры: ALL, NO, 0,1, YEAR_FORM, ALL,-1"
    )
    
    # ИЗМЕНЕНО: убрали choices
    form_year = models.CharField(
        max_length=50, blank=True, 
        verbose_name='Форма "на год"',
        help_text="Примеры: ALL, NO, 0,1, ALL,-1"
    )
    
    doc_type = models.CharField(max_length=10, choices=DOC_TYPES, verbose_name="Тип")
    form_type = models.CharField(max_length=20, choices=FORM_TYPE_CHOICES, default='all_projects', verbose_name="Классификация")
    
    # ИЗМЕНЕНО: теперь ManyToMany для выбора нескольких узлов
    hierarchy_nodes = models.ManyToManyField(
        "HierarchyNode", 
        blank=True, 
        verbose_name="Узлы иерархии (для ветки)",
        help_text="Заполняется только если выбрана классификация 'ограничена веткой'"
    )
    
    # ИЗМЕНЕНО: max_length=10 для поддержки форм 11.1, 11.2 и т.д.
    form_number = models.CharField(max_length=10, blank=True, verbose_name="Номер формы")
    sheet_name = models.CharField(max_length=50, blank=True, verbose_name="Лист")
    name = models.CharField(max_length=250, verbose_name="Название")
    
    # ИЗМЕНЕНО: переименовано и добавлены новые варианты
    by_year_inside = models.CharField(
        max_length=50, blank=True, 
        verbose_name="Раскрывается по годам внутри формы",
        help_text="Примеры: ALL, NO, 0,1, YEAR_FORM, ALL,-1"
    )
    
    # ИЗМЕНЕНО: переименовано
    form_year = models.CharField(
        max_length=50, blank=True, 
        verbose_name='Форма "на год"',
        help_text="Примеры: ALL, NO, 0,1, ALL,-1"
    )

    is_active = models.BooleanField(default=True, verbose_name="Активная")

    allow_duplicate_projects = models.BooleanField(
        default=False,
        verbose_name="Допускает дубли проектов",
        help_text="Если стоит галочка, на листе допускаются повторяющиеся коды проектов. Используется для многостраничных форм (например, форма 20)."
    )
    # НОВОЕ ПОЛЕ:
    is_main = models.BooleanField(
            default=False, 
            verbose_name="Основная форма",
            help_text="Только одна форма может быть основной (сейчас это Форма 2). Без неё интерпретация невозможна."
        )

    is_multisheet = models.BooleanField(
        default=False,
        verbose_name="Многостраничная форма",
        help_text="Если стоит галочка, при загрузке файла система обрабатывает все листы группы form_number."
    )

    is_sheet_main = models.BooleanField(
        default=False,
        verbose_name="Основной лист для сверки",
        help_text="Используется в отдельной сверке многостраничной формы (например, 20.3)."
    )

    RECONCILIATION_CHECK_CHOICES = [
        ('main', 'Основная сверка проектов'),
        ('form20', 'Сверка формы 20'),
        ('none', 'Не участвует в сверках'),
    ]

    reconciliation_check = models.CharField(
        max_length=20,
        choices=RECONCILIATION_CHECK_CHOICES,
        default='main',
        verbose_name="Участие в сверках",
        help_text="Какая сверка обрабатывает эту форму."
    )

    class Meta:
        verbose_name = "Регламентная форма"


        verbose_name_plural = "Регламентные формы"
        ordering = ['doc_type', 'form_number', 'sheet_name']

    def __str__(self):
        if self.doc_type == 'form':
            # Если в названии уже есть "Форма", не дублируем
            if self.name.lower().startswith('форма'):
                return self.name
            return f"Форма {self.form_number}: {self.name[:60]}"
        return f"Паспорт, лист «{self.sheet_name}»"

class HierarchyNode(models.Model):
    code = models.CharField(max_length=20, unique=True, verbose_name="Номер группы")
    name = models.CharField(max_length=500, verbose_name="Наименование")
    short_name = models.CharField(
        max_length=150, blank=True,
        verbose_name="Короткое наименование",
        help_text="Для отображения в интерфейсе и списках. Полное наименование хранится в поле name."
    )
    parent = models.ForeignKey(
        'self', on_delete=models.CASCADE,
        null=True, blank=True, related_name='children',
        verbose_name="Родительский узел",
    )
    level = models.IntegerField(default=0, verbose_name="Уровень иерархии (1,2,3,4)")
    project_assign_level = models.IntegerField(
        default=0,
        verbose_name="Уровень присвоения проектов",
        help_text="0 — суммирующий, 1 — группировочный, 2 — можно присвоить проект, 3 — сумма без проектов, "
                  "4 — группа, к 5 уровню (подниматься по форме до Г и искать дочерний 5-й узел)",
    )

    sort_key = models.CharField(
        max_length=100, blank=True, default='', editable=False,
        verbose_name="Ключ сортировки",
        help_text="Автозаполняется из кода. Используется для математической сортировки."
    )


    class Meta:
        verbose_name = "Узел иерархии ИПР"
        verbose_name_plural = "Иерархия ИПР"
        ordering = ['sort_key']

    def save(self, *args, **kwargs):
        # Автозаполнение sort_key из code: 1.1.3.1 -> 0001.0001.0003.0001
        if self.code:
            self.sort_key = '.'.join(p.zfill(4) for p in self.code.split('.'))
        super().save(*args, **kwargs)

    def __str__(self):
        return f"{self.code} — {self.name[:80]}"

    @property
    def allows_projects(self):
        return self.project_assign_level == 2


class IPRVersion(models.Model):
    code = models.CharField(max_length=100, unique=True, blank=True, verbose_name="Код ИПР")
    tso = models.ForeignKey(TSO, on_delete=models.PROTECT, verbose_name="ТСО")
    subject_rf = models.ForeignKey(SubjectRF, on_delete=models.PROTECT, verbose_name="Субъект РФ")
    year_start = models.IntegerField(verbose_name="Год начала")
    year_end = models.IntegerField(verbose_name="Год окончания")
    year_disclosure = models.IntegerField(verbose_name="Год раскрытия")
    version_number = models.IntegerField(default=0, verbose_name="Номер версии")
    is_approved = models.BooleanField(default=False, verbose_name="Утверждённая версия")
    order_number = models.CharField(max_length=20, blank=True, verbose_name="Номер приказа об утверждении")
    order_date = models.DateField(null=True, blank=True, verbose_name="Дата приказа об утверждении")
    comparison_approved = models.ForeignKey(
        'self', on_delete=models.SET_NULL, null=True, blank=True,
        related_name='as_approved_for',
        verbose_name="Для сравнения: утверждённая версия прошлого года",
    )
    comparison_previous = models.ForeignKey(
        'self', on_delete=models.SET_NULL, null=True, blank=True,
        related_name='as_previous_for',
        verbose_name="Для сравнения: предыдущая итерация текущего года",
    )
    publication_date = models.DateField(null=True, blank=True, verbose_name="Дата публикации")
    planned_check_date = models.DateField(null=True, blank=True, verbose_name="Плановая дата окончания проверки")
    actual_check_date = models.DateField(null=True, blank=True, verbose_name="Фактическая дата проверки")
    note = models.TextField(blank=True, verbose_name="Примечание")
    result = models.TextField(blank=True, verbose_name="Результат проверки")
    status = models.ForeignKey(Status, on_delete=models.SET_NULL, null=True, blank=True, verbose_name="Статус")
    # НОВОЕ ПОЛЕ: Статус проверки сходимости проектов
    RECONCILIATION_CHOICES = [
        ('NOT_RUN', 'Не выполнена'),
        ('OK', 'Без ошибок'),
        ('ERROR', 'С ошибками'),
    ]
    reconciliation_status = models.CharField(
        max_length=10,
        choices=RECONCILIATION_CHOICES,
        default='NOT_RUN',
        verbose_name="Статус проверки проектов"
    )
    
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    is_processing_projects = models.BooleanField(default=False, verbose_name="Идет обработка проектов")

    created_by = models.ForeignKey(
        'auth.User', on_delete=models.SET_NULL, null=True, blank=True,
        related_name='created_ipr_versions',
        verbose_name="Автор версии"
    )
    is_deleting = models.BooleanField(default=False, verbose_name="Идёт удаление версии ИПР")


    class Meta:
        verbose_name = "Версия ИПР"
        verbose_name_plural = "Версии ИПР"
        ordering = ['-year_disclosure', 'tso', '-version_number']
        unique_together = ['tso', 'subject_rf', 'year_disclosure', 'version_number']

    def save(self, *args, **kwargs):
        # 1. Определяем, изменились ли ключевые поля (ТСО, Субъект, Год раскрытия)
        is_new = self.pk is None
        fields_changed = False
        
        if not is_new:
            try:
                orig = IPRVersion.objects.get(pk=self.pk)
                if (orig.tso_id != self.tso_id or 
                    orig.subject_rf_id != self.subject_rf_id or 
                    orig.year_disclosure != self.year_disclosure):
                    fields_changed = True
            except IPRVersion.DoesNotExist:
                is_new = True

        # 2. Если это новая запись или изменились ключевые поля — пересчитываем версию
        if is_new or fields_changed:
            max_num = IPRVersion.objects.filter(
                tso=self.tso,
                subject_rf=self.subject_rf,
                year_disclosure=self.year_disclosure,
            ).exclude(pk=self.pk).aggregate(m=models.Max('version_number'))['m'] or 0
            self.version_number = max_num + 1

        # 3. Формируем код
        self.code = (
            f"{self.tso.abbreviation}-"
            f"{self.subject_rf.code:02d}:"
            f"{self.year_disclosure}-"
            f"{self.version_number:02d} ("
            f"{self.year_start}-{self.year_end})"
        )

        super().save(*args, **kwargs)

    def __str__(self):
        return self.code or f"ИПР {self.tso} {self.year_disclosure} (v{self.version_number})"

    is_reconciling = models.BooleanField(default=False, verbose_name="Идет расчет сверки")
    is_clearing = models.BooleanField(default=False, verbose_name="Идет очистка данных")


class Project(models.Model):
    """Мастер-справочник проектов ТСО (сквозной, не привязан к версии ИПР)."""
    tso = models.ForeignKey(TSO, on_delete=models.CASCADE, verbose_name="ТСО")
    subject_rf = models.ForeignKey(SubjectRF, on_delete=models.CASCADE, verbose_name="Субъект РФ") # <-- НОВОЕ
    project_code = models.CharField(max_length=100, verbose_name="Идентификатор проекта от ТСО")
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        verbose_name = "Проект (мастер)"
        verbose_name_plural = "Проекты (мастер-справочник)"
        ordering = ['project_code']
        # Уникальность теперь по ТСО + Субъект + Код
        unique_together = ['tso', 'subject_rf', 'project_code'] # <-- ИЗМЕНЕНО

    def __str__(self):
        return f"{self.project_code} ({self.tso.short_name}, {self.subject_rf.name})"

class ProjectVersion(models.Model):
    """Версия проекта в конкретной версии ИПР (техническая связка)."""
    project = models.ForeignKey(
        Project, on_delete=models.CASCADE,
        related_name='versions',
        verbose_name="Мастер-проект",
    )
    ipr_version = models.ForeignKey(
        IPRVersion, on_delete=models.CASCADE,
        related_name='project_versions',
        verbose_name="Версия ИПР",
    )
    version_number = models.IntegerField(default=0, verbose_name="Номер версии проекта")
    code = models.CharField(max_length=150, blank=True, verbose_name="Код версии проекта")
    
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        verbose_name = "Версия проекта"
        verbose_name_plural = "Версии проектов"
        ordering = ['project__project_code', '-version_number']
        unique_together = ['project', 'ipr_version']

    @staticmethod
    def make_code(project_code, version_number):
        return f"{project_code}/V{version_number:03d}"

    def save(self, *args, **kwargs):
        # Автонумерация версии
        if not self.version_number:
            max_v = ProjectVersion.objects.filter(
                project=self.project
            ).aggregate(m=models.Max('version_number'))['m'] or 0
            self.version_number = max_v + 1

        # Код версии
        self.code = ProjectVersion.make_code(self.project.project_code, self.version_number)
        super().save(*args, **kwargs)

    def __str__(self):
        return self.code or f"{self.project.project_code} v{self.version_number}"

class ProjectFormLink(models.Model):
    # Ссылка на версию проекта (ЧТО мы нашли)
    project_version = models.ForeignKey(
        'ProjectVersion', 
        on_delete=models.CASCADE, 
        related_name='form_links',
        verbose_name="Версия проекта"
    )
    
    # Ссылка на загруженную форму (ГДЕ мы это нашли)
    uploaded_form = models.ForeignKey(
        'UploadedForm', 
        on_delete=models.CASCADE, 
        related_name='project_links',
        verbose_name="Загруженная форма"
    )
    
    # Ссылка на узел иерархии из справочника (ИНТЕРПРЕТИРОВАННЫЙ код)
    hierarchy_node = models.ForeignKey(
        'HierarchyNode', 
        on_delete=models.SET_NULL, # Если узел удалят из справочника, связь просто обнулится
        null=True, 
        blank=True,
        verbose_name="Узел иерархии"
    )
    
    created_at = models.DateTimeField(
        auto_now_add=True, 
        verbose_name="Дата создания"
    )

    class Meta:
        verbose_name = "Связь проекта и формы"
        verbose_name_plural = "Связи проектов и форм"
        # Защита от дублей: один проект (версия) в одной форме может быть только один раз
        unique_together = ('project_version', 'uploaded_form')

    def __str__(self):
        return f"{self.project_version} в {self.uploaded_form}"

# МОДЕЛИ ДЛЯ ЭТАПА 2: ЗАГРУЗКА И ИНТЕРПРЕТАЦИЯ
# ==========================================

class UploadedForm(models.Model):
    """Хранит загруженный файл 'как есть' (Staging)."""
    ipr_version = models.ForeignKey(IPRVersion, on_delete=models.CASCADE, related_name='uploaded_forms', verbose_name="Версия ИПР")
    reg_form = models.ForeignKey(RegForm, on_delete=models.PROTECT, verbose_name="Тип формы")

    form_year = models.IntegerField(null=True, blank=True, verbose_name="Год формы")

    file_name = models.CharField(max_length=255, blank=True, verbose_name="Имя файла")

    STATUS_CHOICES = [
        ('pending', 'Ожидает'),
        ('loading', 'Выполняется загрузка...'),
        ('success', 'Загружена'),
        ('creating_projects', 'Создаются проекты...'),
        ('projects_created', 'Проекты созданы'),
        ('deleting', 'Выполняется удаление...'),
        ('error', 'Ошибка'),
    ]

    status = models.CharField(max_length=20, choices=STATUS_CHOICES, default='pending', verbose_name="Статус")
    error_log = models.TextField(blank=True, verbose_name="Лог ошибок")
    uploaded_at = models.DateTimeField(auto_now_add=True)

    progress_current = models.IntegerField(default=0, verbose_name="Обработано строк")
    progress_total = models.IntegerField(default=0, verbose_name="Всего проектов")
    raw_row_count = models.IntegerField(default=0, verbose_name="Всего строк в файле")

    is_excluded = models.BooleanField(
        default=False,
        verbose_name="Исключена из настроек",
        help_text="Ставится автоматически, если форма загружена, но в справочнике стала неактивной"
    )
    temp_file_path = models.CharField(max_length=500, blank=True, verbose_name="Путь к временному файлу")

    def __str__(self):
        form_name = self.reg_form.name if self.reg_form else "Без формы"
        year = f" (год: {self.form_year})" if self.form_year else ""
        file_info = f" - {self.file_name}" if self.file_name else " - (файл не загружен)"
        return f"{form_name}{year}{file_info}"

    class Meta:
        verbose_name = "Загруженная форма"
        verbose_name_plural = "Загруженные формы"
        unique_together = ['ipr_version', 'reg_form', 'form_year']
        constraints = [
            models.UniqueConstraint(
                fields=['ipr_version', 'reg_form'],
                condition=models.Q(form_year__isnull=True),
                name='unique_form_without_year'
            )
        ]

class UploadedFormRawData(models.Model):
    """Тяжелые сырые данные (JSON) вынесены в отдельную таблицу."""
    uploaded_form = models.OneToOneField(
        UploadedForm, 
        on_delete=models.CASCADE, 
        related_name='rawdata',
        verbose_name="Загруженная форма"
    )
    data = models.JSONField(verbose_name="Сырые данные (JSON)")

    class Meta:
        verbose_name = "Сырые данные формы"
        verbose_name_plural = "Сырые данные форм"

    def __str__(self):
        return f"Данные для: {self.uploaded_form}"

class InterpretedData(models.Model):
    """Хранит данные, разложенные по проектам."""
    uploaded_form = models.ForeignKey(UploadedForm, on_delete=models.CASCADE, related_name='interpreted_rows', verbose_name="Исходная форма")
    project = models.ForeignKey(Project, on_delete=models.CASCADE, verbose_name="Проект")
    data = models.JSONField(verbose_name="Интерпретированные данные (JSON)")
    is_valid = models.BooleanField(default=True, verbose_name="Без ошибок")
    error_message = models.TextField(blank=True, verbose_name="Ошибка интерпретации")

    class Meta:
        verbose_name = "Интерпретированные данные"
        verbose_name_plural = "Интерпретированные данные"

class UnifiedProjectData(models.Model):
    """Единая модель данных проекта (агрегирует данные из всех форм)."""
    project_version = models.OneToOneField(ProjectVersion, on_delete=models.CASCADE, related_name='unified_data', verbose_name="Версия проекта")
    data = models.JSONField(verbose_name="Единая модель (JSON)")
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        verbose_name = "Единая модель проекта"
        verbose_name_plural = "Единые модели проектов"


class ReconciliationResult(models.Model):
    """Хранит результаты проверки сходимости проектов."""
    STATUS_CHOICES = [
        ('OK', 'Без ошибок'),
        ('ERROR', 'С ошибками'),
    ]

    ipr_version = models.ForeignKey(
        IPRVersion, 
        on_delete=models.CASCADE, 
        related_name='reconciliation_results',
        verbose_name="Версия ИПР"
    )
    project = models.ForeignKey(
        Project, 
        on_delete=models.CASCADE,
        verbose_name="Проект"
    )
    hierarchy_code = models.CharField(
        max_length=50, 
        blank=True, 
        null=True, 
        verbose_name="Код иерархии"
    )
    overall_status = models.CharField(
        max_length=10, 
        choices=STATUS_CHOICES, 
        default='OK',
        verbose_name="Общий статус"
    )
    
    # Здесь будет храниться словарь: {"id_загруженной_формы": "код_статуса"}
    # Например: {"1": "GREEN_PLUS", "2": "RED_MINUS"}
    form_statuses = models.JSONField(
        default=dict, 
        verbose_name="Статусы по формам"
    )
    
    error_notes = models.TextField(
        blank=True, 
        verbose_name="Примечание"
    )
    
    created_at = models.DateTimeField(
        auto_now_add=True, 
        verbose_name="Дата проверки"
    )

    class Meta:
        verbose_name = "Результат сверки"
        verbose_name_plural = "Результаты сверки"
        # Уникальность: в одной ИПР у одного проекта с одинаковой иерархией только один результат
        unique_together = ('ipr_version', 'project', 'hierarchy_code')

    def __str__(self):
        return f"Сверка: {self.project.project_code} (иер: {self.hierarchy_code})"        

class Notification(models.Model):
    """Адресное уведомление пользователя."""
    user = models.ForeignKey(User, on_delete=models.CASCADE, related_name='notifications', verbose_name="Пользователь")
    message = models.TextField(verbose_name="Текст уведомления")
    created_at = models.DateTimeField(auto_now_add=True, verbose_name="Дата создания")
    is_read = models.BooleanField(default=False, verbose_name="Прочитано")

    class Meta:
        verbose_name = "Уведомление"
        verbose_name_plural = "Уведомления"
        ordering = ['-created_at']

    def __str__(self):
        return f"{self.user.username}: {self.message[:50]}"