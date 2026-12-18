import pandas as pd
from sklearn.model_selection import train_test_split
from sklearn.linear_model import LinearRegression
import warnings
warnings.filterwarnings("ignore")

#1 dataset load
data=pd.read_csv(r"C:\Users\user\OneDrive\Desktop\sem1.csv")

#2 dataset preprocessing
data= data.dropna()

# determine independent and dependent variable
x= data[["sem1"]]  #independent var
y= data[["sem4"]] #dependent var)

#split dataset into training and testing set
x_train,x_test,y_train,y_test=train_test_split(x,y,test_size=0.2)

#create ML model
model=LinearRegression()

#train ML
model.fit(x_train,y_train)

#test ML model
sem1 =int(input("enter sem1 marks:"))
prediction = model.predict([[sem1]])

print("predicted sem4 marks is :", round(prediction[0][0]))

