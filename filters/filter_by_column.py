def filter_by_column(df, column, value):
    return df[column].apply(lambda x: value in x.split(', '))
