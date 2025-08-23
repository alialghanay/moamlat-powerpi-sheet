from django.db import models
from .bank import Bank

class PowerPiAccountsSheet(models.Model):
    bank_name = models.ForeignKey(Bank, on_delete=models.CASCADE)
    merchant = models.BigIntegerField()
    personal = models.BigIntegerField()
    created_at = models.DateTimeField(auto_now_add=True)
    
    @property
    def total(self):
        return self.merchant + self.personal
    
    def __str__(self):
        return f"{getattr(self.bank_name, 'name', '')} | Total: {self.total}"
