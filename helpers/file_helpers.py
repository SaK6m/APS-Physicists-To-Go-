import os

def get_valid_filename(prompt):
    ALLOWED_EXTENSION = {".xlsx"}
    while True:
        filename = input(prompt)
        extension = os.path.splitext(filename)[1]
        if extension in ALLOWED_EXTENSION:
            return filename
        else:
            print("Check your file extension. Only .xlsx files are allowed.")
