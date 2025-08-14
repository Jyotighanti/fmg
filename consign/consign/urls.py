"""
URL configuration for consign project.

The `urlpatterns` list routes URLs to views. For more information please see:
    https://docs.djangoproject.com/en/5.2/topics/http/urls/
Examples:
Function views
    1. Add an import:  from my_app import views
    2. Add a URL to urlpatterns:  path('', views.home, name='home')
Class-based views
    1. Add an import:  from other_app.views import Home
    2. Add a URL to urlpatterns:  path('', Home.as_view(), name='home')
Including another URLconf
    1. Import the include() function: from django.urls import include, path
    2. Add a URL to urlpatterns:  path('blog/', include('blog.urls'))
"""
from django.contrib import admin
from django.urls import path
from consign_app import views
from django.conf import settings
from django.conf.urls.static import static
from consign_app import views as pwa_views
from django.views.decorators.cache import cache_page




urlpatterns = [
    path('admin/', admin.site.urls),

    path('', views.userlogin, name='userlogin'),

    path('offline/', cache_page(settings.PWA_APP_NAME)(pwa_views.OfflineView.as_view())),


    path('booking/', views.booking, name='booking'),
    path('booking_list', views.booking_list, name='booking_list'),
    path('export_booking_excel/', views.export_booking_excel, name='export_booking_excel'),
    # urls.py
    path('booking/edit/<str:booking_no>/', views.booking_edit, name='booking_edit'),

    path('booking/delete/<str:booking_no>/', views.booking_delete, name='booking_delete'),

    path('booking/<int:booking_id>/products/', views.booking_products, name='booking_products'),
    path('get_booking_products/<str:booking_no>/', views.get_booking_products, name='get_booking_products'),
    path('get_booking_details/<str:booking_no>/', views.get_booking_details, name='get_booking_details'),

    path('reschedule_followup/', views.reschedule_followup, name='reschedule_followup'),
    path('print_booking/', views.print_booking, name='print_booking'),
]
if settings.DEBUG:
    urlpatterns += static(settings.MEDIA_URL, document_root=settings.MEDIA_ROOT)