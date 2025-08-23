from django.contrib import admin
from core.models import PurchaseProcess

@admin.register(PurchaseProcess)
class PurchaseProcessAdmin(admin.ModelAdmin):
    pass
