from django.contrib import admin
from core.models import PowerPiAccountsSheet

@admin.register(PowerPiAccountsSheet)
class PowerPiAccountsSheetAdmin(admin.ModelAdmin):
    pass
