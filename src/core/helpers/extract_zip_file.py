import zipfile
import os
from typing import NoReturn

def extract_zip_file(zip_path: str, extract_to: str) -> NoReturn:
    """
    Extracts a zip file to a specified directory.

    Args:
        zip_path (str): The path to the .zip file.
        extract_to (str): The directory where the contents will be extracted.
    """
    if not os.path.exists(zip_path):
        raise FileNotFoundError(f"The file {zip_path} does not exist.")

    # Create the extraction directory if it doesn't exist
    os.makedirs(extract_to, exist_ok=True)

    try:
        with zipfile.ZipFile(zip_path, 'r') as zip_ref:
            zip_ref.extractall(extract_to)
            print(f"Successfully extracted {zip_path} to {extract_to}")
    except zipfile.BadZipFile:
        print(f"Error: '{zip_path}' is not a valid zip file.")
    except Exception as e:
        print(f"An error occurred during extraction: {e}")
