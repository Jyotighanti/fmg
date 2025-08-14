import datetime
import json
import os
import random
from collections import defaultdict
from datetime import datetime
from datetime import timedelta

from consign.settings import BASE_DIR
from consign_app.models import (Login, Booking,RescheduleRecord)
from django.contrib import messages
from django.core.exceptions import ObjectDoesNotExist
from django.core.files.storage import FileSystemStorage
from django.db.models import Count, Q, Max
from django.db.models.fields import return_None
from django.http import JsonResponse
from django.shortcuts import render, reverse, redirect, get_object_or_404
from django.views.decorators.csrf import csrf_exempt
from django.views.decorators.http import require_POST
import pandas as pd
from django.shortcuts import redirect
from django.utils.timezone import now
from django.contrib import messages

# Create your views here.
from django.views.generic import TemplateView
class OfflineView(TemplateView):
    template_name = 'offline.html'  #

# Create your views here.
def index(request):
    return render(request, 'index.html')

def userlogin(request):
    if request.method == "POST":
        username = request.POST.get('t1')
        password = request.POST.get('t2')
        request.session['username'] = username
        ucount = Login.objects.filter(username=username).count()
        if ucount >= 1:
            udata = Login.objects.get(username=username)
            upass = udata.password
            utype = udata.utype
            if password == upass:
                request.session['utype'] = utype
                if utype == 'user':
                    return render(request, 'user_home.html')
                if utype == 'admin':
                    return render(request, 'admin_home.html')
                if utype == 'branch':
                    return render(request, 'branch_home.html')
                if utype == 'staff':
                    return render(request, 'staff_home.html')
            else:
                return render(request, 'userlogin.html', {'msg': 'Invalid Password'})
        else:
            return render(request, 'userlogin.html', {'msg': 'Invalid Username'})
    return render(request, 'userlogin.html')

def admin_home(request):
    return render(request, 'admin_home.html')


def generate_booking_no():
    last_booking = Booking.objects.order_by('-id').first()
    if last_booking and last_booking.booking_no:
        # Extract number and increment (assumes format BK00001)
        last_num = int(last_booking.booking_no[2:])
        return f"BK{last_num + 1:05d}"
    else:
        return "BK00001"

def booking(request):
    success_msg = None
    booking_no = generate_booking_no()

    if request.method == "POST":
        posted_booking_no = request.POST.get('booking_no', booking_no).strip()

        place = request.POST.get('place', '').strip()
        mobile = request.POST.get('mobile_no', '').strip()
        whatsapp_no = request.POST.get('wa_no', '').strip()
        followup_date_str = request.POST.get('followup_date', '').strip()
        followed_person = request.POST.get('followed_person_no', '').strip()
        status_str = request.POST.get('status', '').strip()

        product_list = request.POST.getlist('product[]')
        product_description_list = request.POST.getlist('product_description[]')
        rate_list = request.POST.getlist('rate[]')

        try:
            followup_date = datetime.strptime(followup_date_str, '%Y-%m-%d').date() if followup_date_str else None
        except ValueError:
            followup_date = None

        # Save status as "Yes" or "No" or empty string if invalid
        if status_str in ["Yes", "No"]:
            status = status_str
        else:
            status = ""

        # Save one Booking per product + description + rate
        for product, description, rate in zip(product_list, product_description_list, rate_list):
            if product.strip():
                Booking.objects.create(
                    booking_no=posted_booking_no,
                    product=product.strip(),
                    product_description=description.strip(),
                    place=place,
                    mobile=mobile,
                    wa_no=whatsapp_no,
                    product_rates=rate.strip(),
                    followup_date=followup_date,
                    followed_person=followed_person,
                    status=status
                )

        # Redirect to avoid resubmission on refresh
        return redirect('booking')

    return render(request, 'booking.html', {'booking_no': booking_no, 'success_msg': success_msg})

from django.db.models import Sum, Max, FloatField, ExpressionWrapper
from django.shortcuts import render
from .models import Booking

def booking_list(request):
    # Filters
    from_date = request.POST.get('from_date')
    booking_no = request.POST.get('booking_no') or request.POST.get('lrno')
    place = request.POST.get('place')

    # Step 1: Group by booking_no and aggregate for main table
    bookings_qs = (
        Booking.objects.values('booking_no')
        .annotate(
            total_rate=Sum('product_rates'),
            place=Max('place'),
            mobile=Max('mobile'),
            wa_no=Max('wa_no'),
            followup_date=Max('followup_date'),
            followed_person=Max('followed_person'),
            status=Max('status')
        )
    )

    if from_date:
        bookings_qs = bookings_qs.filter(followup_date=from_date)
    if booking_no:
        bookings_qs = bookings_qs.filter(booking_no__icontains=booking_no)
    if place:
        bookings_qs = bookings_qs.filter(place__icontains=place)

    # Step 2: Prepare consolidated list
    consolidated_bookings = []
    for b in bookings_qs:
        # Fetch all products for modal display
        products_list = list(
            Booking.objects.filter(booking_no=b['booking_no'])
            .values('product', 'product_rates')
        )

        consolidated_bookings.append({
            'booking_no': b['booking_no'],
            'product': '',  # blank in main table
            'place': b['place'],
            'mobile': b['mobile'],
            'wa_no': b['wa_no'],
            'product_rates': b['total_rate'],
            'followup_date': b['followup_date'],
            'followed_person': b['followed_person'],
            'status': b['status'],
            'products_list': products_list  # for modal
        })

    return render(request, 'booking_list.html', {'bookings': consolidated_bookings})

def get_booking_products(request, booking_no):
    bookings = Booking.objects.filter(booking_no=booking_no)
    products = list(bookings.values('product', 'product_description', 'product_rates'))
    return JsonResponse({'products': products})

import openpyxl
from openpyxl.utils import get_column_letter
from django.http import HttpResponse


def booking_products(request, booking_id):
    try:
        booking = Booking.objects.get(id=booking_id)
    except Booking.DoesNotExist:
        return JsonResponse({'error': 'Booking not found'}, status=404)

    products = Booking.objects.filter(booking_no=booking.booking_no).values('product', 'product_rates')
    return JsonResponse({'products': list(products)})

def export_booking_excel(request):
    # Get filters from GET or POST, matching your form fields
    from_date = request.POST.get('from_date')
    booking_no = request.POST.get('booking_no')
    place = request.POST.get('place')

    bookings = Booking.objects.all().order_by('-id')

    if from_date:
        bookings = bookings.filter(followup_date=from_date)
    if booking_no:
        bookings = bookings.filter(booking_no__icontains=booking_no)
    if place:
        bookings = bookings.filter(place__icontains=place)

    # Create an Excel workbook and sheet
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Bookings"

    # Define headers
    headers = ['Booking No', 'Product','Product Description', 'Place', 'Mobile', 'WhatsApp No', 'Rate', 'Followup Date', 'Followed Person', 'Status']
    ws.append(headers)

    # Fill data rows
    for b in bookings:
        ws.append([
            b.booking_no,
            b.product,
            b.product_description,
            b.place,
            b.mobile,
            b.wa_no,
            b.product_rates,
            b.followup_date.strftime('%Y-%m-%d') if b.followup_date else '',
            b.followed_person,
            b.status
        ])

    # Adjust column widths
    for col_num, col_title in enumerate(headers, 1):
        col_letter = get_column_letter(col_num)
        ws.column_dimensions[col_letter].width = max(len(col_title)+2, 15)

    # Prepare HTTP response with Excel file
    response = HttpResponse(
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )
    response['Content-Disposition'] = 'attachment; filename=bookings.xlsx'

    wb.save(response)
    return response

from django.shortcuts import get_object_or_404, redirect
from django.views.decorators.http import require_POST

@require_POST
def booking_delete(request, pk):
    booking = get_object_or_404(Booking, pk=pk)
    booking.delete()
    return redirect('booking_list')  # redirect to your bookings listing page

from django.shortcuts import render, get_object_or_404, redirect
from datetime import datetime
from .models import Booking

from datetime import datetime
from django.shortcuts import render, redirect
from .models import Booking
def booking_edit(request, booking_no):
    bookings = Booking.objects.filter(booking_no=booking_no)
    if not bookings.exists():
        return redirect('booking')

    first_booking = bookings.first()

    if request.method == "POST":
        place = request.POST.get('place', '').strip()
        mobile = request.POST.get('mobile_no', '').strip()
        whatsapp_no = request.POST.get('wa_no', '').strip()
        followup_date_str = request.POST.get('followup_date', '').strip()
        followed_person = request.POST.get('followed_person_no', '').strip()
        status = request.POST.get('status', '').strip()

        product_list = request.POST.getlist('product[]')
        description_list = request.POST.getlist('product_description[]')
        rate_list = request.POST.getlist('rate[]')

        try:
            followup_date = datetime.strptime(followup_date_str, '%Y-%m-%d').date() if followup_date_str else None
        except ValueError:
            followup_date = None

        bookings.delete()

        for product, description, rate in zip(product_list, description_list, rate_list):
            if product.strip():
                Booking.objects.create(
                    booking_no=booking_no,
                    product=product.strip(),
                    product_description=description.strip(),
                    place=place,
                    mobile=mobile,
                    wa_no=whatsapp_no,
                    product_rates=rate.strip(),
                    followup_date=followup_date,
                    followed_person=followed_person,
                    status=status
                )

        return redirect('booking_list')

    context = {
        'booking_no': booking_no,
        'place': first_booking.place,
        'mobile_no': first_booking.mobile,
        'wa_no': first_booking.wa_no,
        'followup_date': first_booking.followup_date.strftime('%Y-%m-%d') if first_booking.followup_date else '',
        'followed_person_no': first_booking.followed_person,
        'status': first_booking.status,
        'products': list(bookings.values('product', 'product_description', 'product_rates')),
    }

    return render(request, 'booking_edit.html', context)

from django.shortcuts import get_object_or_404
from django.utils.timezone import now

def reschedule_followup(request):
    if request.method == "POST":
        booking_no = request.POST.get("booking_no")
        rescheduled_date = request.POST.get("rescheduled_date")
        remarks = request.POST.get("remarks")

        # Get the first booking for this booking_no
        booking = Booking.objects.filter(booking_no=booking_no).first()
        if not booking:
            messages.error(request, "Booking not found.")
            return redirect('booking_list')

        # Save history
        RescheduleRecord.objects.create(
            booking_no=booking_no,
            previous_followup_date=booking.followup_date,
            rescheduled_date=rescheduled_date,
            remarks=remarks,
            created_at=now()
        )

        # Update follow-up date for ALL rows with this booking_no
        Booking.objects.filter(booking_no=booking_no).update(followup_date=rescheduled_date)

        messages.success(request, "Follow-up rescheduled successfully!")
        return redirect('booking_list')

def get_booking_details(request, booking_no):
    bookings = Booking.objects.filter(booking_no=booking_no)

    if not bookings.exists():
        return JsonResponse({"error": "Booking not found"}, status=404)

    first = bookings.first()

    # Collect product details for View Products modal
    products = []
    for b in bookings:
        products.append({
            "product": b.product,
            "product_description": b.product_description,
            "product_rates": b.product_rates,
        })

    # Create comma-separated strings for Reschedule modal
    all_products = ", ".join(b.product for b in bookings if b.product)
    all_descriptions = ", ".join(b.product_description for b in bookings if b.product_description)
    all_rates = ", ".join(b.product_rates for b in bookings if b.product_rates)

    return JsonResponse({
        "booking": {
            "booking_no": first.booking_no,
            "place": first.place,
            "mobile": first.mobile,
            "wa_no": first.wa_no,
            "products": all_products,
            "product_descriptions": all_descriptions,
            "rates": all_rates,
            "followup_date": first.followup_date.strftime('%Y-%m-%d') if first.followup_date else "",
            "followed_person": first.followed_person,
            "status": first.status,
        },
        "products": products
    })




def print_booking(request):
    from_date = request.POST.get('from_date')
    booking_no = request.POST.get('booking_no')
    place = request.POST.get('place')

    bookings = Booking.objects.all().order_by('-id')

    if from_date:
        bookings = bookings.filter(followup_date=from_date)
    if booking_no:
        bookings = bookings.filter(booking_no__icontains=booking_no)
    if place:
        bookings = bookings.filter(place__icontains=place)

    context = {
        'bookings': bookings,
    }
    return render(request, 'booking_print.html', context)
