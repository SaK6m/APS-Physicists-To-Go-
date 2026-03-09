import pandas as pd

def clean_data(data):
    return [' ' if pd.isna(x) else x for x in data]
