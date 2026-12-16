from django.urls import path
from . import views

urlpatterns = [
    path('', views.home, name='home'),
    path('tso/', views.tso_list, name='tso_list'),
    path('subjects/', views.subject_list, name='subject_list'),

    # Версии ИПР
    path('ipr/', views.ipr_list, name='ipr_list'),
    path('ipr/export/', views.ipr_export, name='ipr_export'),
    path('ipr/new/', views.ipr_create, name='ipr_create'),
    path('ipr/<int:pk>/', views.ipr_detail, name='ipr_detail'),
    path('ipr/<int:pk>/edit/', views.ipr_edit, name='ipr_edit'),
    path('ipr/<int:pk>/delete/', views.ipr_delete, name='ipr_delete'),
    path('ipr/<int:pk>/copy/', views.ipr_copy, name='ipr_copy'),
    path('ipr/<int:ipr_pk>/regenerate-forms/', views.regenerate_forms, name='regenerate_forms'),
    path('profile/', views.profile_view, name='profile'),
    path('ipr/<int:pk>/tech/', views.ipr_tech_info, name='ipr_tech_info'),    
    
    # Загрузка и интерпретация
    path('ipr/<int:pk>/upload/', views.ipr_upload_list, name='ipr_upload_list'),
    path('ipr/<int:pk>/upload/export/', views.ipr_upload_export, name='ipr_upload_export'),
    path('ipr/<int:ipr_pk>/interpret/<int:upload_id>/', views.interpret_form, name='interpret_form'),
    path('ipr/<int:ipr_pk>/reconcile/', views.reconcile_projects, name='reconcile_projects'),    
    path('ipr/<int:ipr_pk>/upload/<int:upload_id>/create-projects/', views.create_projects_for_form, name='create_projects_for_form'),
    path('ipr/<int:ipr_pk>/upload/<int:upload_id>/delete/', views.delete_uploaded_file, name='delete_uploaded_file'),
    path('ipr/<int:ipr_pk>/clear-all/', views.clear_all_data, name='clear_all_data'),
    path('ipr/<int:ipr_pk>/upload/<int:form_id>/<str:year>/', views.upload_form_file, name='upload_form_file'),
    
    # Вкладка для проверки форм
    path('ipr/<int:ipr_pk>/reconcile/matrix/', views.project_reconciliation_matrix, name='project_reconciliation_matrix'),
    path('ipr/<int:ipr_pk>/reconcile/export/', views.export_reconcile_matrix, name='export_reconcile_matrix'),   
    
    # Версии проектов
    path('ipr/<int:ipr_pk>/projects/', views.project_list, name='project_list'),
    path('ipr/<int:ipr_pk>/projects/export/', views.project_export, name='project_export'),
    path('ipr/<int:ipr_pk>/projects/new/', views.project_create, name='project_create'),
    path('ipr/<int:ipr_pk>/projects/<int:pk>/edit/', views.project_edit, name='project_edit'),
    path('ipr/<int:ipr_pk>/projects/<int:pk>/delete/', views.project_delete, name='project_delete'),
    
    # Служебные
    path('shutdown/', views.shutdown_app, name='shutdown_app'),

    # Уведомления
    path('api/notifications/', views.api_get_notifications, name='api_notifications'),
    path('api/notifications/mark-read/', views.api_mark_notifications_read, name='api_notifications_mark_read'),
]