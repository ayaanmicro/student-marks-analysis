import pandas as pd

#load student dataset
df=pd.read_csv("student_score.csv") 

#Display all students records
print(df)

#display first 5 record
print("\n FIRST FIVE")
print(df.head())

#display dataset information
print("\n DATASET INFORMATION")
print(df.info()) 

#Display number of rows and columns
print("\n DATASET SHAPE")
print(df.shape)  

#All the column names
print("\n COLUMN NAMES")
print(df.columns.tolist())

# Checks missing values
print("\nMISSING VALUES")
print(df.isnull().sum()) 

#Checks the duplicate values
print("\nDUPLICATE RECORDS")
print(df.duplicated().sum()) 

#Checks data types 
print("\nDATA TYPES")
print(df.dtypes) 

#Statisitcal summary
print("\nSTATISTICAL SUMMARY")
print(df.describe()) 