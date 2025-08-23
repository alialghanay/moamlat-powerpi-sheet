from django.urls import path
from core.views import PowerPiProcessSheetUploadView

app_name = "core"

urlpatterns = [
    # POST a .zip file containing saved Power BI HTMLs
    path("sheets/process/", PowerPiProcessSheetUploadView.as_view(), name="process_sheet"),
]