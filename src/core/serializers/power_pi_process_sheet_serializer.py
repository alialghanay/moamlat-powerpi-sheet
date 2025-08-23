from rest_framework import serializers
from core.models import PowerPiProcessSheet
from .purchase_process_serializer import PurchaseProcessSerializer


class PowerPiProcessSheetSerializer(serializers.ModelSerializer):
    # Accept nested purchase data for create/update, but make them optional on partial updates
    p2m = PurchaseProcessSerializer(required=False)
    p2p = PurchaseProcessSerializer(required=False)
    m2m = PurchaseProcessSerializer(required=False)
    # Accept bank as a plain string (bank name); we'll resolve to Bank in create/update
    bank = serializers.CharField()

    class Meta:
        model = PowerPiProcessSheet
        fields = ["id", "title", "p2m", "p2p", "m2m", "bank"]

    # ---------- helpers ----------
    def _get_or_create_bank(self, name: str):
        from core.models.bank import Bank
        if name is None:
            raise serializers.ValidationError({"bank": "This field is required."})
        existing = Bank.objects.filter(name__iexact=name).first()
        return existing or Bank.objects.create(name=name)

    def _upsert_purchase(self, existing, payload):
        """
        Create or update a PurchaseProcess based on provided payload.
        - If payload includes id: update that PurchaseProcess and (optionally) replace existing.
        - If payload has quantity/value without id: update existing in place; if none exists, create new.
        - When replacing, delete the old existing object to avoid orphans.
        """
        from core.models import PurchaseProcess

        if payload is None:
            return existing

        pid = payload.get("id") if isinstance(payload, dict) else None
        qty = payload.get("quantity") if isinstance(payload, dict) else None
        val = payload.get("value") if isinstance(payload, dict) else None

        if pid:
            try:
                target = PurchaseProcess.objects.get(id=pid)
            except PurchaseProcess.DoesNotExist:
                raise serializers.ValidationError({"purchase": f"PurchaseProcess with id={pid} not found"})
            if qty is not None:
                target.quantity = qty
            if val is not None:
                target.value = val
            target.save()
            if existing and existing.id != target.id:
                existing.delete()
            return target

        if existing:
            if qty is not None:
                existing.quantity = qty
            if val is not None:
                existing.value = val
            existing.save()
            return existing

        return PurchaseProcess.objects.create(
            quantity=qty or 0,
            value=val or 0,
        )

    # ---------- representation ----------
    def to_representation(self, instance):
        data = super().to_representation(instance)
        # Map bank to the name string
        data["bank"] = getattr(getattr(instance, "bank_name", None), "name", None)
        return data

    # ---------- writes ----------
    def create(self, validated_data):
        bank_name_str = validated_data.pop("bank", None)
        p2m_payload = validated_data.pop("p2m", None)
        p2p_payload = validated_data.pop("p2p", None)
        m2m_payload = validated_data.pop("m2m", None)

        bank_obj = self._get_or_create_bank(bank_name_str)

        p2m_obj = self._upsert_purchase(None, p2m_payload)
        p2p_obj = self._upsert_purchase(None, p2p_payload)
        m2m_obj = self._upsert_purchase(None, m2m_payload)

        return PowerPiProcessSheet.objects.create(
            bank_name=bank_obj,
            p2m=p2m_obj,
            p2p=p2p_obj,
            m2m=m2m_obj,
            **validated_data,
        )

    def update(self, instance, validated_data):
        bank_name_str = validated_data.pop("bank", None)
        if bank_name_str is not None:
            instance.bank_name = self._get_or_create_bank(bank_name_str)

        # Handle nested updates/replacements
        if "p2m" in validated_data:
            instance.p2m = self._upsert_purchase(instance.p2m, validated_data.pop("p2m"))
        if "p2p" in validated_data:
            instance.p2p = self._upsert_purchase(instance.p2p, validated_data.pop("p2p"))
        if "m2m" in validated_data:
            instance.m2m = self._upsert_purchase(instance.m2m, validated_data.pop("m2m"))

        # Update remaining simple fields (e.g., title)
        for attr, value in validated_data.items():
            setattr(instance, attr, value)
        instance.save()
        return instance
