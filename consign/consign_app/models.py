from django.db import models

# Create your models here.
class Login(models.Model):
    username = models.CharField(max_length=50)
    password = models.CharField(max_length=50)
    name = models.CharField(max_length=50,null=True)
    utype = models.CharField(max_length=50)



class Booking(models.Model):
    booking_no = models.CharField(max_length=250, null=True)  # no unique constraint
    product = models.CharField(max_length=250, null=False)  # product name or code
    product_description = models.CharField(max_length=800, null=False)  # product name or code
    place = models.CharField(max_length=250, null=True, blank=True)
    mobile = models.CharField(max_length=250, null=True, blank=True)
    wa_no = models.CharField(max_length=15, null=True, blank=True)
    product_rates = models.CharField(max_length=50, null=True, blank=True)  # store single rate per record
    followup_date = models.DateField(null=True, blank=True)
    followed_person = models.CharField(max_length=150, null=True, blank=True)
    status = models.CharField(max_length=250, null=True, blank=True)

    def __str__(self):
        return f"Booking {self.booking_no} - {self.product} - {self.place}"



class RescheduleRecord(models.Model):
    booking_no = models.CharField(max_length=50)
    previous_followup_date = models.DateField(null=True, blank=True)  # Old follow-up date
    rescheduled_date = models.DateField()
    remarks = models.TextField()
    created_at = models.DateTimeField(auto_now_add=True)
