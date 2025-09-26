from django.urls import path
from . import views


urlpatterns = [
    path('', views.call_data, name='call_data'),
    path('process/', views.process_file, name='process_file'), 
]