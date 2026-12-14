import pandas as pd
import os

df=pd.read_csv("student_score.csv") 

#Display first 5 record
print("\n FIRST FIVE")
print(df.head())

#Original dataset
print("ORIGINAL DATASET")
print(df.shape)  

# Checks missing values
print("\nMISSING VALUES")
print(df.isnull().sum()) 

#Checks the duplicate values
print("\nDUPLICATE RECORDS")
print(df.duplicated().sum()) 

#Checks data types 
print("\nDATA TYPES")
print(df.dtypes) 

#Check unnamed column
print("UNNAMED COLUMN")
print(df["Unnamed: 0"].head())

# Check sibling values
print("SIBLING VALUES")
print(df["NrSiblings"].value_counts(dropna= False)) #value_counts() count the unique values

#creating clean data

#Remov the unwanted column
df=df.drop(columns=["Unnamed: 0"])

#Fill blank text columns with "Unknown" and blank NrSiblings with whole-number median
text_cols = df.select_dtypes(exclude="number").columns
df[text_cols] = df[text_cols].fillna("Unknown")
df["NrSiblings"] = df["NrSiblings"].fillna(df["NrSiblings"].median()).astype(int)

#check remaining columns
print("CLEANED COLUMN")
print(df.columns.tolist())

#verify the missing value
print("REMAINING MISSING VALUES")
print(df.isnull().sum())

#create output directory 
os.makedirs("output", exist_ok=True)

#Save cleaned dataset
df.to_csv("output/cleaned_student.csv", index=False)

print("CLEANED DATASET SAVED SUCCESSFULLY")
print("Final shape:", df.shape)