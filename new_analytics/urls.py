from django.urls import path
from . import views


urlpatterns = [
    path('', views.new_analytics, name='new_analytics'),
    path('process/', views.process_file, name='new_analytics_process_file'), 
]