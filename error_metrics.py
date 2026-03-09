# -*- coding: utf-8 -*-
"""
Created on Fri Sep 24 11:23:13 2021

@author: Ghasemi
"""



def error(): 
    x=input("enter realvalue without space")
    digit_map=map(int,x)
    list1=list(digit_map)
    y=input("enter predictvalue without space")
    digit_map=map(int,y)
    list2=list(digit_map)
    zipped_lists=zip(list1,list2)
    c=[(x-y)**2 for (x,y) in zipped_lists]
    print(c)
    s=0
    m=0
    for i in c:
        i=i+s
        s=i
        m+=1
    MSE=i/m
    print(MSE)
    import math
    RMSE=math.sqrt(MSE)
    print(RMSE)
    
    import xlwt
    book=xlwt.Workbook()
    sheet1=book.add_sheet("output")
    sheet1.write(0,1,"predictvalue")
    sheet1.write(0,0,"realvalue")
    sheet1.write(0,2,"MSE")
    sheet1.write(0,3,"RMSE")
    sheet1.write(1,2,MSE)
    sheet1.write(1,3,RMSE)
    k=0
    for n in list1:
        k=k+1
        sheet1.write(k,0,n)
    j=0
    for m in list2:
        j=j+1
        sheet1.write(j,1,m)       
    book.save("result.xls")


"**********************************************************"
def CRM():
    x=input("enter realvalues without space")
    digit_map=map(int,x)
    list1=list(digit_map)
    y=input("enter predictvalue withot space")
    digit_map=map(int,y)
    list2=list(digit_map)
    print(list1)
    print(list2)
    s=0
    for i in list1:
        i=i+s
        s=i
    print(s)
    m=0    
    for j in list2:
        j=j+m
        m=j
    print(m)
    CRM=abs(s-m)/s 
    print(CRM)
     
    import xlwt
    book=xlwt.Workbook()
    sheet1=book.add_sheet("output")
    sheet1.write(0,1,"predictvalue")
    sheet1.write(0,0,"realvalue")
    sheet1.write(0,2,"CRM")
    sheet1.write(1,2,CRM)
    k=0
    for n in list1:
        k=k+1
        sheet1.write(k,0,n)
    j=0
    for m in list2:
        j=j+1
        sheet1.write(j,1,m)       
    book.save("result5.xls")   
    






    
    
    

        
     