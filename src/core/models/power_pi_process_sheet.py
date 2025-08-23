from django.db import models
from .purchase_process import PurchaseProcess
from .bank import Bank
class PowerPiProcessSheet(models.Model):
    title = models.CharField(max_length=255, db_column='col_title')
    p2m = models.ForeignKey(PurchaseProcess, on_delete=models.CASCADE, related_name="process_p2m")
    p2p = models.ForeignKey(PurchaseProcess, on_delete=models.CASCADE, related_name="process_p2p")
    m2m = models.ForeignKey(PurchaseProcess, on_delete=models.CASCADE, related_name="process_m2m")
    bank_name = models.ForeignKey(Bank, on_delete=models.CASCADE)
    created_at = models.DateTimeField(auto_now_add=True)
