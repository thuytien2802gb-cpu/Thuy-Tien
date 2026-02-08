import pandas as pd 
import numpy as np
import re


import os
print(os.getcwd())
df = pd.read_csv(r"c:\Users\GIA THY\Downloads\Pyramid.csv")


# filtering duplicate Unternehmensnamen
df = df.drop_duplicates(subset=['Unternehmensname'])
print(df.head())

df["firmen_clean"] = (
    df["Firmenname (Rechnung)"]
    .astype(str)
    .str.lower()
    .str.strip()
    .str.replace(r"\s+", " ", regex=True)
)

duplicates = (
    df["firmen_clean"]
    .value_counts()
    .reset_index()
)

duplicates.columns = ["firmen_clean", "count"]

duplicates = duplicates[duplicates["count"] > 1]
duplicates

df_unique = df.drop_duplicates(subset=["firmen_clean"], keep="first")

duplicates = (
    df_unique["firmen_clean"]
    .value_counts()
    .reset_index()
)

duplicates.columns = ["firmen_clean", "count"]

duplicates = duplicates[duplicates["count"] > 1]
duplicates

df_unique = df_unique.drop(columns=["firmen_clean"])
df_unique.to_csv("Pyramid_unique1.csv", index=False)

df_unique["list"] = df_unique["Bedarf an Studierenden"].str.split("\n")

# explode thành nhiều dòng
df2 = df_unique.explode("list")

# tách thành 2 cột
df2[["Fakultät", "Bedarf"]] = df2["list"].str.split(":", expand=True)

df2["Bedarf"] = df2["Bedarf"].astype(int)
df2["Fakultät"] = df2["Fakultät"].str.strip()

# groupby và sum
result = df2.groupby("Fakultät")["Bedarf"].sum().reset_index()

print(result)

with pd.ExcelWriter(r"C:\Users\GIA THY\Downloads\Pyramid Rechnungs- und Ausstellerdaten.xlsx", engine="openpyxl") as writer:
    
    # sheet dữ liệu gốc
    df_unique.to_excel(writer, sheet_name="Data", index=False)
    
    # sheet tổng Bedarf theo Fakultät
    result.to_excel(writer, sheet_name="Total Bedarf nach Fakultät", index=False)
