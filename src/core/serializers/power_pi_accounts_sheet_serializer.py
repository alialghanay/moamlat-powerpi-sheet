from rest_framework import serializers
from core.models import PowerPiAccountsSheet


class PowerPiAccountsSheetSerializer(serializers.ModelSerializer):
    # Accept bank as a name string; map to bank_name FK internally
    bank = serializers.CharField()
    total = serializers.SerializerMethodField()

    class Meta:
        model = PowerPiAccountsSheet
        fields = ["id", "bank", "merchant", "personal", "total"]

    def _get_or_create_bank(self, name: str):
        from core.models import Bank
        if not name:
            raise serializers.ValidationError({"bank": "This field is required."})
        existing = Bank.objects.filter(name__iexact=name).first()
        return existing or Bank.objects.create(name=name)

    def to_representation(self, instance):
        data = super().to_representation(instance)
        # Represent bank as the name string
        data["bank"] = getattr(getattr(instance, "bank_name", None), "name", None)
        return data

    def get_total(self, obj):
        return obj.merchant + obj.personal

    def create(self, validated_data):
        bank_name_str = validated_data.pop("bank", None)
        bank_obj = self._get_or_create_bank(bank_name_str)
        return PowerPiAccountsSheet.objects.create(bank_name=bank_obj, **validated_data)

    def update(self, instance, validated_data):
        bank_name_str = validated_data.pop("bank", None)
        if bank_name_str is not None:
            instance.bank_name = self._get_or_create_bank(bank_name_str)
        for attr, value in validated_data.items():
            setattr(instance, attr, value)
        instance.save()
        return instance