from django.urls import path
from . import views

app_name = 'aftersales'

urlpatterns = [
    path('', views.AfterSalesRecordListView.as_view(), name='list'),
    path('detail/<int:pk>/', views.AfterSalesRecordDetailView.as_view(), name='detail'),
    path('create/', views.AfterSalesRecordCreateView.as_view(), name='create'),
    path('update/<int:pk>/', views.AfterSalesRecordUpdateView.as_view(), name='update'),
    path('delete/<int:pk>/', views.AfterSalesRecordDeleteView.as_view(), name='delete'),
    path('import/', views.AfterSalesRecordImportView.as_view(), name='import'),
    path('export/', views.AfterSalesRecordExportView.as_view(), name='export'),
]