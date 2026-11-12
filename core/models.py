from django.db import models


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

    class Meta:
        verbose_name = "Статус"
        verbose_name_plural = "Статусы"
        ordering = ['entity_type', 'code']
        unique_together = ['entity_type', 'code']

    def __str__(self):
        return f"{self.entity_type}: {self.name}"


class RegForm(models.Model):
    DOC_TYPES = [('form', 'Регламентная форма'), ('passport', 'Паспорт')]
    doc_type = models.CharField(max_length=10, choices=DOC_TYPES, verbose_name="Тип")
    form_number = models.CharField(max_length=2, blank=True, verbose_name="Номер формы")
    sheet_name = models.CharField(max_length=50, blank=True, verbose_name="Название листа (для паспорта)")
    name = models.CharField(max_length=250, verbose_name="Название")
    by_project = models.BooleanField(default=False, verbose_name="Раскрывается по проектам")
    by_year = models.BooleanField(default=False, verbose_name="Раскрывается по годам")
    contains_all_projects = models.BooleanField(
        default=True,
        verbose_name="Содержит все проекты ИПР"
    )

    class Meta:
        verbose_name = "Регламентная форма"
        verbose_name_plural = "Регламентные формы"
        ordering = ['doc_type', 'form_number', 'sheet_name']

    def __str__(self):
        if self.doc_type == 'form':
            return f"Форма {self.form_number}: {self.name[:60]}"
        return f"Паспорт, лист «{self.sheet_name}»"


class HierarchyNode(models.Model):
    code = models.CharField(max_length=20, unique=True, verbose_name="Номер группы")
    name = models.CharField(max_length=500, verbose_name="Наименование")
    parent = models.ForeignKey(
        'self', on_delete=models.CASCADE,
        null=True, blank=True, related_name='children',
        verbose_name="Родительский узел",
    )
    level = models.IntegerField(default=0, verbose_name="Уровень иерархии (1,2,3,4)")
    project_assign_level = models.IntegerField(
        default=0,
        verbose_name="Уровень присвоения проектов",
        help_text="0 — суммирующий, 1 — группировочный, 2 — можно присвоить проект, 3 — сумма без проектов",
    )
    order = models.IntegerField(default=0, verbose_name="Порядок сортировки")

    class Meta:
        verbose_name = "Узел иерархии ИПР"
        verbose_name_plural = "Иерархия ИПР"
        ordering = ['order', 'code']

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
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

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


class Project(models.Model):
    """Мастер-справочник проектов ТСО (сквозной, не привязан к ИПР)."""
    tso = models.ForeignKey(TSO, on_delete=models.CASCADE, verbose_name="ТСО")
    project_code = models.CharField(max_length=100, verbose_name="Идентификатор проекта от ТСО")
    created_at = models.DateTimeField(auto_now_add=True)

    class Meta:
        verbose_name = "Проект (мастер)"
        verbose_name_plural = "Проекты (мастер-справочник)"
        ordering = ['project_code']
        unique_together = ['tso', 'project_code']

    def __str__(self):
        return f"{self.project_code} ({self.tso.short_name})"


class ProjectVersion(models.Model):
    """Версия проекта в конкретной версии ИПР."""
    STAGE_CHOICES = [
        ('', '—'),
        ('П', 'П — проектирование'),
        ('С', 'С — строительство'),
        ('Н', 'Н — новое строительство'),
        ('И', 'И — иное'),
        ('З', 'З — завершён'),
    ]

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
    code = models.CharField(max_length=150, unique=True, blank=True, verbose_name="Код версии проекта")
    name = models.CharField(max_length=500, verbose_name="Наименование проекта")

    # Два поля иерархии: загруженное и справочное
    hierarchy_code = models.CharField(
        max_length=20, blank=True,
        verbose_name="Код узла иерархии (как в форме)",
        help_text="Например, 1.1.1.3",
    )
    hierarchy_node = models.ForeignKey(
        HierarchyNode, on_delete=models.PROTECT,
        null=True, blank=True,
        verbose_name="Узел иерархии (справочник)",
        help_text="Заполняется автоматически, если код найден в справочнике",
    )

    stage = models.CharField(max_length=2, choices=STAGE_CHOICES, blank=True, verbose_name="Стадия реализации")
    year_start = models.IntegerField(null=True, blank=True, verbose_name="Год начала")
    year_end = models.IntegerField(null=True, blank=True, verbose_name="Год окончания")
    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    class Meta:
        verbose_name = "Версия проекта"
        verbose_name_plural = "Версии проектов"
        ordering = ['project__project_code', '-version_number']
        unique_together = ['project', 'ipr_version']

    def save(self, *args, **kwargs):
        # Автонумерация версии
        if not self.version_number:
            max_v = ProjectVersion.objects.filter(
                project=self.project
            ).aggregate(m=models.Max('version_number'))['m'] or 0
            self.version_number = max_v + 1

        # Код версии
        self.code = f"{self.project.project_code}/V{self.version_number:03d}"

        # Автопоиск узла иерархии по коду (если код задан)
        if self.hierarchy_code:
            self.hierarchy_node = HierarchyNode.objects.filter(code=self.hierarchy_code).first()
        else:
            self.hierarchy_node = None

        super().save(*args, **kwargs)

    def __str__(self):
        return self.code or f"{self.project.project_code} v{self.version_number}"

    @property
    def hierarchy_status(self):
        """Статус сопоставления узла: 'ok' / 'not_found' / 'wrong_level' / 'empty'."""
        if not self.hierarchy_code:
            return 'empty'
        if not self.hierarchy_node:
            return 'not_found'
        if self.hierarchy_node.project_assign_level != 2:
            return 'wrong_level'
        return 'ok'