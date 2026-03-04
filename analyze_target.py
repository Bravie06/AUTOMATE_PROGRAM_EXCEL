import pandas as pd

df = pd.read_excel('files/source.xlsx')

print("Columns:", list(df.columns))

print("\nSample LNCEL names:")
print(df['LNCEL name'].dropna().unique()[:20])

print("\nAre there category fields in source?")
for col in df.columns:
    if 'cat' in col.lower() or 'stat' in col.lower():
        print(col)

