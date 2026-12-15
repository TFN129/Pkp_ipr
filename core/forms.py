from django import forms
from .models import IPRVersion, ProjectVersion


class IPRVersionForm(forms.ModelForm):

    class Meta:
        model = IPRVersion
        fields = [
            'tso', 'subject_rf',
            'year_start', 'year_end', 'year_disclosure',
            'is_approved',
            'order_number', 'order_date',
            'comparison_approved', 'comparison_previous',
            'publication_date', 'planned_check_date', 'actual_check_date',
            'status', 'note',
        ]
        widgets = {
            'order_date': forms.DateInput(attrs={'type': 'date'}),
            'publication_date': forms.DateInput(attrs={'type': 'date'}),
            'planned_check_date': forms.DateInput(attrs={'type': 'date'}),
            'actual_check_date': forms.DateInput(attrs={'type': 'date'}),
            'note': forms.Textarea(attrs={'rows': 3}),
            
            # Настройка полей для ввода годов
            'year_start': forms.NumberInput(attrs={'min': 2000, 'max': 2100, 'step': 1, 'placeholder': 'Например: 2025'}),
            'year_end': forms.NumberInput(attrs={'min': 2000, 'max': 2100, 'step': 1, 'placeholder': 'Например: 2030'}),
            'year_disclosure': forms.NumberInput(attrs={'min': 2000, 'max': 2100, 'step': 1, 'placeholder': 'Например: 2025'}),
        }

    def __init__(self, *args, **kwargs):
        # Забираем параметр is_copy из аргументов (если его нет, то False)
        is_copy = kwargs.pop('is_copy', False)
        
        super().__init__(*args, **kwargs)
        instance = kwargs.get('instance')

        # Если это копия, мы притворяемся, что это создание новой записи
        is_edit = instance and instance.pk and not is_copy

        if not is_edit:
            # === РЕЖИМ СОЗДАНИЯ ИЛИ КОПИРОВАНИЯ ===
            self.fields['comparison_approved'].queryset = IPRVersion.objects.none()
            self.fields['comparison_approved'].disabled = True
            self.fields['comparison_approved'].help_text = "Доступно только после сохранения версии ИПР"

            self.fields['comparison_previous'].queryset = IPRVersion.objects.none()
            self.fields['comparison_previous'].disabled = True
            self.fields['comparison_previous'].help_text = "Доступно только после сохранения версии ИПР"
        
        else:
            # === РЕЖИМ РЕДАКТИРОВАНИЯ ===
            self.fields['comparison_approved'].queryset = IPRVersion.objects.filter(
                tso=instance.tso,
                subject_rf=instance.subject_rf,
                year_start=instance.year_start - 1,
                is_approved=True
            )
            self.fields['comparison_previous'].queryset = IPRVersion.objects.filter(
                tso=instance.tso,
                subject_rf=instance.subject_rf,
                year_disclosure=instance.year_disclosure
            ).exclude(pk=instance.pk)

        self.fields['comparison_approved'].empty_label = "— не выбрано —"
        self.fields['comparison_previous'].empty_label = "— не выбрано —"
    def clean(self):
        cleaned = super().clean()
        ys = cleaned.get('year_start')
        ye = cleaned.get('year_end')
        is_approved = cleaned.get('is_approved')
        on = cleaned.get('order_number')
        od = cleaned.get('order_date')

        if ys and ye and ye <= ys:
            raise forms.ValidationError("Год окончания должен быть больше года начала")
        if is_approved and (not on or not od):
            raise forms.ValidationError(
                "Если стоит флаг «Утверждённая версия», нужно заполнить «Номер приказа» и «Дата приказа»"
            )
        return cleaned


class ProjectVersionForm(forms.ModelForm):
    """Форма создания/редактирования версии проекта."""
    project_code = forms.CharField(
        max_length=100,
        label="Идентификатор проекта от ТСО",
        help_text="Например, E_726372",
    )

    class Meta:
        model = ProjectVersion
    class Meta:
        model = ProjectVersion
        fields = ['project', 'ipr_version']
        
        widgets = {
            'hierarchy_code': forms.TextInput(attrs={
                'placeholder': 'Например, 1.1.1.3',
            }),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        instance = kwargs.get('instance')
        if instance and instance.pk:
            self.fields['project_code'].initial = instance.project.project_code

    def clean(self):
        cleaned = super().clean()
        ys = cleaned.get('year_start')
        ye = cleaned.get('year_end')
        if ys and ye and ye <= ys:
            raise forms.ValidationError("Год окончания должен быть больше года начала")
        return cleaned

from django.contrib.auth.models import User

class UserProfileForm(forms.ModelForm):
    """Форма для редактирования профиля пользователя."""
    class Meta:
        model = User
        fields = ['first_name', 'last_name', 'email']
        labels = {
            'first_name': 'Имя',
            'last_name': 'Фамилия',
            'email': 'Email',
        }
        widgets = {
            'first_name': forms.TextInput(attrs={'class': 'form-control'}),
            'last_name': forms.TextInput(attrs={'class': 'form-control'}),
            'email': forms.EmailInput(attrs={'class': 'form-control'}),
        }   