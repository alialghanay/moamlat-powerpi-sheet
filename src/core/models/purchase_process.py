from django.db import models

class PurchaseProcess(models.Model):
    quantity = models.BigIntegerField()
    value = models.BigIntegerField()