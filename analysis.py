import pandas as pd

#Load the dataset
df=pd.read_csv("student_score.csv")

print("DATASET LOADED SUCCESSFULLY")
print(df.head())

#define subject column
subjects = [
    "MathScore",
    "ReadingScore",
    "WritingScore"
]

#Calculate total marks
df["TotalMarks"]= df[subjects].sum(axis=1)

#Calculate %
df["Percentage"]=(df["TotalMarks"]/300)*100

print("STUDENT PERFORMANCE")
print(df[["TotalMarks","Percentage"]].head())

#Calculate subject avg
subject_avg=df[subjects].mean()
print("SUBJECT-WISE AVERAGE MARKS")
print(subject_avg)

#Find highest and lowest performing subjects
print("HIGHEST AVG SUBJECT:")
print(subject_avg.idxmax())


print("LOWEST AVG SUBJECT:")
print(subject_avg.idxmin())

#groupwise performance
gp=df.groupby("Gender")[subjects].mean()
print("GENDER-WISE PERFORMANCE")
print(gp)


#overall performance by study hr
st=df.groupby("WklyStudyHours")[subjects].mean()
print("STUDY HOURS ANALYSIS")
print(st)

test=df.groupby("TestPrep")[subjects].mean()
print("TEST PREPARATION ANALYSIS:")
print(test)