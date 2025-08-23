from django.contrib import admin
from core.models import PowerPiProcessSheet

@admin.register(PowerPiProcessSheet)
class PowerPiProcessSheetAdmin(admin.ModelAdmin):
    pass
