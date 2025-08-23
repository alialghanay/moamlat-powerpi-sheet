from django.db import models

from django.core.exceptions import ValidationError

class Bank(models.Model):
    name = models.CharField(max_length=255, unique=True)

    def clean(self):
        if Bank.objects.filter(name__iexact=self.name).exclude(id=self.id).exists():
            raise ValidationError("Bank with this name already exists.")

    def __str__(self):
        return self.name