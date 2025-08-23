from core.serializers import PowerPiProcessSheetSerializer
from core.helpers import (
	extract_zip_file,
	extract_power_pi_process_sheet,
	build_powerpi_process_sheets_response,
)

from rest_framework.views import APIView
from rest_framework.response import Response
from rest_framework import status
from rest_framework.parsers import MultiPartParser, FormParser

import os
import tempfile
import shutil


class PowerPiProcessSheetUploadView(APIView):
	"""
	POST a .zip file containing saved Power BI HTML export(s).
	- Extracts the archive
	- Parses HTML into serializer-aligned payload(s)
	- Saves PowerPiProcessSheet records (with nested purchases and bank by name)
	- Returns an Excel file summarizing saved rows (CSV fallback if openpyxl unavailable)
	"""

	parser_classes = [MultiPartParser, FormParser]

	def post(self, request, *args, **kwargs):
		uploaded = request.FILES.get("file")
		if not uploaded:
			return Response({"detail": "file is required (.zip)"}, status=status.HTTP_400_BAD_REQUEST)
		if not uploaded.name.lower().endswith(".zip"):
			return Response({"detail": "Only .zip files are accepted"}, status=status.HTTP_400_BAD_REQUEST)

		tmpdir = tempfile.mkdtemp(prefix="powerpi_zip_")
		tmpzip = os.path.join(tmpdir, uploaded.name)
		try:
			with open(tmpzip, "wb+") as f:
				for chunk in uploaded.chunks():
					f.write(chunk)

			extract_to = os.path.join(tmpdir, "extracted")
			extract_zip_file(tmpzip, extract_to)

			# Find HTML files
			html_paths = []
			for root, _, files in os.walk(extract_to):
				for name in files:
					if name.lower().endswith((".html", ".htm")):
						html_paths.append(os.path.join(root, name))

			if not html_paths:
				return Response({"detail": "No HTML files found in archive"}, status=status.HTTP_400_BAD_REQUEST)

			created = []
			errors = []
			for html_path in html_paths:
				base_title = os.path.splitext(os.path.basename(html_path))[0]
				try:
					payloads_or_one = extract_power_pi_process_sheet(
						html_path,
						export_all=True,
						sheet_name=base_title,
					)
					payloads = payloads_or_one if isinstance(payloads_or_one, list) else [payloads_or_one]
					for payload in payloads:
						serializer = PowerPiProcessSheetSerializer(data=payload)
						serializer.is_valid(raise_exception=True)
						obj = serializer.save()
						created.append(obj)
				except Exception as e:
					errors.append(f"{base_title}: {e}")

			# Build response via helper (Excel or CSV fallback)
			try:
				resp = build_powerpi_process_sheets_response(created, errors)
			except Exception as e:
				return Response({"detail": f"Failed to build response: {e}"}, status=status.HTTP_500_INTERNAL_SERVER_ERROR)

			return resp
		finally:
			shutil.rmtree(tmpdir, ignore_errors=True)

