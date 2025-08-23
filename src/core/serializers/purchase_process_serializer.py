from rest_framework import serializers
from core.models import PurchaseProcess

class PurchaseProcessSerializer(serializers.ModelSerializer):
    class Meta:
        model = PurchaseProcess
        fields = ["id", "quantity", "value"]