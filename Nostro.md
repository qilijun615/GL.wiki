#!/usr/bin/env python
# coding: utf-8

# In[33]:


# -*- coding: utf-8 -*-
"""
Created on Fri Mar 20 15:42:42 2020

@author: jierenchia
"""

########################################################################################################
#               LOAD Packages                                                                          #
#                                                                                                      #  
########################################################################################################

import os, glob, re, sys
import pandas as pd
import numpy as np
from datetime import datetime, timedelta
from openpyxl import load_workbook
from openpyxl.worksheet.datavalidation import DataValidation

from configparser import ConfigParser
from sqlalchemy import create_engine


#configur = ConfigParser()
#configur.read('env-configuration.ini')

# Get the file path for cnf file
#cnf_path = configur.get('File_Path', 'cnf_path')

#configurobj = ConfigParser()    

# Read Config ini file
#configurobj.read('$HOME/.my.cnf')


#vdb_server = configurobj.get('CONTROLTOWER','host')
#vdb_port = configurobj.get('CONTROLTOWER', 'port')
#vdb_user = configurobj.get('CONTROLTOWER', 'user')
#vdb_password = configurobj.get('CONTROLTOWER', 'password')
#vdb_database = configurobj.get('CONTROLTOWER', 'database')

#vdb_obj_tbl_pri = configur.get('Database_Objects', 'db_gl_breaks')


# Update engine configuration detail for writing to DB
#engine = create_engine("mysql+pymysql://{user}:{pw}@{server}:{port}/{db}"
 #                       .format(server=vdb_server,
  #                              port=int(vdb_port),
   #                             user=vdb_user,
   #                             pw=vdb_password,
    #                            db=vdb_database)).connect()
########################################################################################################
#               LOAD RSU FILE as INPUT                                                                 #
#                                                                                                      #  
########################################################################################################
networkpath=r'\\NASSGDCW1AVC1\TMO_Archive\TMO_Archive\SG Nostro Outstanding Reports'
os.chdir(networkpath)

datetime_str = datetime.now().strftime("%y%m%d")

def prev_date():
    if datetime.strptime(datetime_str,"%y%m%d").strftime("%A")=="Monday":
        return (datetime.strptime(datetime_str,"%y%m%d")+timedelta(days=-3)).strftime("%y%m%d")
    else:
        return (datetime.strptime(datetime_str,"%y%m%d")+timedelta(days=-1)).strftime("%y%m%d")

#filename1=r'GL Breaks/Nostro/Input/Daily_Outstanding_Nostro_Singapore_' + datetime_str + '.xlsx'    
filename1=r'GL Breaks/Nostro/Input/Daily_Outstanding_Nostro_Singapore_' + prev_date() + '.xlsx'

try:
    df=pd.concat([pd.read_excel(x,skiprows=3,na_values=[''],converters={'Business Entity': lambda x: str(x)}) for x in glob.glob(filename1)])
except Exception as ex:
    print(ex)
    print('Please upload Nostro RSU file for date ' + prev_date())

    sys.exit('No input file found')    

  
    
df=df.loc[(df['Business Entity'].isin(['0308','7421','0699']))|(df['Business Entity'].str.startswith('0750',na=False))]    
df.fillna('',inplace=True)
df.drop('Remarks',axis=1,inplace=True)   

print('RSU File '+prev_date()+' is loaded')





########################################################################################################
#              LOAD Transaction table from shared folder                                               #
#                                                                                                      #  
########################################################################################################


txnmx=pd.concat([pd.read_csv(x,sep='~') for x in glob.glob(r'GL Breaks/Reference Data/*_MX_Transactions*.csv')])
txnmx.drop_duplicates(subset='component number',inplace=True)

########################################################################################################
#              LOAD PGS from shared folder                                                             #
#                                                                                                      #  
########################################################################################################
PGS=r'GL Breaks/Reference Data/PGS.xlsx'    
df_pgs=pd.read_excel(PGS,na_values='',usecols="A:B")
team_dict=dict(zip(list(df_pgs['Sub Team']),list(df_pgs['Team'])))

########################################################################################################
#              LOAD Processed file as Working                                                          #
#                                                                                                      #  
########################################################################################################
nostrofile='*Nostro*' + '.xlsx'

df_prev=pd.concat([pd.read_excel(x,sheet_names='Sheet1',skiprows=3,na_values=['']) for x in glob.glob(nostrofile)]) 
df_prev.fillna('',inplace=True)
unicode=['Set Id','SubAccount','L/S','Currency','Amount (Original Currency)','Value Date','Reference 1','Reference 3']
df_prev=df_prev[['unicode','Sub-Team','Category','Status','Remarks']]
df_prev.drop_duplicates(subset ="unicode",keep = 'first', inplace = True) 

print(str(df_prev.shape[0])+' yesterday records loaded')

########################################################################################################
#              Merge transaction data on MX Ref                                                        #
#                                                                                                      #  
########################################################################################################
p = re.compile(r'[1-9]\d{7,8}')
df['MX REF']=df['Reference 1'].apply(lambda x:''.join(re.findall(p,x)) if len(str(x))>=8 else '')
df['MX REF']=pd.to_numeric(df['MX REF'])
df=df.merge(txnmx,how='left',left_on='MX REF',right_on='component number')

q= re.compile(r'XS[1-9]\d{9}')
df['isin']=df['Reference 1'].apply(lambda x:''.join(re.findall(q,x)) if 'XS' in x else '')

df_isin=txnmx[['instrument','security code']][txnmx['security code'].str.contains('XS')]
df_isin.drop_duplicates(subset='security code',inplace=True)

df = df.merge(df_isin, how='left', left_on='isin',right_on='security code', suffixes=('', '_new'))
df['instrument'] = np.where(pd.notnull(df['instrument_new']), df['instrument_new'], df['instrument'])
df.drop(['instrument_new','security code_new','security code','isin'], axis=1, inplace=True)
########################################################################################################
#              Create new cols for matching                                                            #
#                                                                                                      #  
########################################################################################################
vec_in=np.array(df['Business Entity'].isin(['0308','0699','7421'])|df['Business Entity'].str.startswith('0750',na=False))
df['Value Date']=pd.to_datetime(df['Value Date'])
df['Amount (SGD Equivalent)']=df['Amount (SGD Equivalent)'].astype(str).replace(',','').astype(float)
df['SGD Amount (Debit/Credit)']=np.where(df['L/S'].isin(['LD','SD']),df['Amount (SGD Equivalent)']*1,df['Amount (SGD Equivalent)']*-1)
df['Original CCY Amount (Debit/Credit)']=np.where(df['L/S'].isin(['LD','SD']),df['Amount (Original Currency)']*1,df['Amount (Original Currency)']*-1)
df['Match']=0

matched_list=[]
cnt=0

########################################################################################################
#              Breaks auto matching function                                                           #
#                                                                                                      #  
########################################################################################################
def match_barcactual(df,pdt='BARCACTUAL'):
    global cnt
    global matched_list
    pdt_list=[i for i, x in enumerate(df['Reference 1'].tolist()) if str(x).startswith(pdt)]
    for i in matched_list:
        if i in pdt_list:
            pdt_list.remove(i)
    id_list=[]
    vdate_list=[]
    amt_list=[]
    curr_list=[]
    for pdt in pdt_list:
        id_list.append(df.loc[pdt,'Set Id'])
        vdate_list.append(df.loc[pdt,'Value Date'])
        amt_list.append(df.loc[pdt,'SGD Amount (Debit/Credit)'])
        curr_list.append(df.loc[pdt,'Currency'])
    for i in range(len(pdt_list)):
        if pdt_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_vdate_match=np.array((vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')<=3)
            vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(amt_list[i]-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(amt_list[i]+1)*-1))
            vec_curr_match=np.array(df['Currency']==curr_list[i])
            vec_match=vec_id_match & vec_vdate_match & vec_amt_match & vec_curr_match & vec_in & vec_unmatched
            if (np.sum(vec_match)==1):
                cnt+=1
                df.loc[pdt_list[i],'Match']='MATCH '+str(cnt)+'A'
                df.loc[vec_match,'Match']='MATCH '+str(cnt)+'A'
                matched_list.append(pdt_list[i])
                for i in df.loc[vec_match].index:
                    matched_list.append(i)

def match_trafcomm(df,pdt='TRAFCOMM'):
    global cnt
    global matched_list
    id_list=[]
    vdate_list=[]
    curr_list=[]
    vec_statement=np.array(df['L/S'].str.startswith('S'))
    vec_fee=np.array(df['Reference 2'].str.startswith('TRAFCOMM',na=False))
    pdt_list=[i for i, x in enumerate(df['Reference 4'].tolist()) if str(x).startswith('TRAFCOMM')]
    vec_trafcomm=np.array(df['Reference 4'].str.startswith('TRAFCOMM',na=False))
    for pdt in pdt_list:
        id_list.append(df.loc[pdt,'Set Id'])
        vdate_list.append(df.loc[pdt,'Value Date'])
        curr_list.append(df.loc[pdt,'Currency'])
    for i in range(len(pdt_list)):
        if pdt_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_curr_match=np.array(df['Currency']==curr_list[i])
            vec_vdate_match=np.array(abs(vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')<=1)
            vec_match=vec_id_match & vec_vdate_match & vec_curr_match & vec_trafcomm & vec_unmatched
            vec_fee_match=vec_id_match & vec_vdate_match & vec_fee & vec_curr_match
            if (np.sum(vec_match)>1) & (np.sum(vec_fee_match)==1):
                net_amt=np.sum(df.loc[vec_match,'SGD Amount (Debit/Credit)'])+np.sum(df.loc[vec_fee_match,'SGD Amount (Debit/Credit)'])
                vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(net_amt-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(net_amt+1)*-1))
                vec_statement_match=vec_id_match & vec_amt_match & vec_curr_match & vec_statement & vec_unmatched
                if (np.sum(vec_statement_match)==1):
                    cnt+=1
                    df.loc[vec_match,'Match']='MATCH '+ str(cnt)+'B'
                    df.loc[vec_fee_match,'Match']='MATCH '+ str(cnt)+'B'
                    df.loc[vec_statement_match,'Match']='MATCH '+ str(cnt)+'B'
                    for i in df.loc[vec_match].index:
                        matched_list.append(i)
                    for i in df.loc[vec_fee_match].index:
                        matched_list.append(i)
                    for i in df.loc[vec_statement_match].index:
                        matched_list.append(i)


def match_lnbr(df,pdt=('LNBR','XSW')):
    global cnt
    global matched_list         
    pdt_list=[i for i, x in enumerate(df['Reference 1']) if str(x).startswith(pdt)]
    for i in matched_list:
        if i in pdt_list:
            pdt_list.remove(i)
    id_list=[]
    vdate_list=[]
    ref1_list=[]
    curr_list=[]
    amt_list=[]
    cp_list=[]
    p = re.compile(r'[1-9]\d{8}')
    vec_lnbr=np.array(df['Reference 1'].str.startswith('LNBR',na=False))
    vec_statement=np.array(df['L/S'].str.startswith('S'))
    for pdt in pdt_list:
        id_list.append(df.loc[pdt,'Set Id'])
        vdate_list.append(df.loc[pdt,'Value Date'])
        curr_list.append(df.loc[pdt,'Currency'])
        ref1_list.append(''.join(re.findall(p,str(df.loc[pdt,'Reference 1']))))
        amt_list.append(df.loc[pdt,'SGD Amount (Debit/Credit)'])
        cp_list.append(str(df.loc[pdt,'Reference 4'])[:12])
    for i in range(len(pdt_list)):
        if pdt_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_vdate_match=np.array((vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')<=3)
            vec_curr_match=np.array(df['Currency']==curr_list[i])
            vec_cp_match=np.array(df['Reference 4'].str.contains(cp_list[i],na=False))
            vec_ref1_match=np.array(df['Reference 1'].str.contains(ref1_list[i],na=False))
            vec_match=vec_id_match & vec_vdate_match & (vec_ref1_match|(vec_cp_match & vec_lnbr)) & vec_curr_match & vec_in & vec_unmatched
            net_amt=np.sum(df.loc[vec_match,'SGD Amount (Debit/Credit)'])
            if (net_amt<10) & (net_amt>-10) & (np.sum(vec_match)>1):
                cnt+=1
                df.loc[vec_match,'Match']='MATCH '+ str(cnt)+'C'
                for i in df.loc[vec_match].index:
                    matched_list.append(i)
            else:
                vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(net_amt-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(net_amt+1)*-1))
                vec_rand_match=vec_id_match & vec_vdate_match & vec_curr_match & vec_amt_match & vec_unmatched & vec_in & np.invert(vec_match)
                if (np.sum(vec_rand_match)==1)&(np.sum(vec_match)>=1):
                    cnt+=1
                    df.loc[vec_match,'Match']='MATCH '+ str(cnt)+'C'
                    df.loc[vec_rand_match,'Match']='MATCH '+ str(cnt)+'C'
                    for i in df.loc[vec_match].index:
                        matched_list.append(i)
                    for i in df.loc[vec_rand_match].index:
                        matched_list.append(i)
                else:
                    vec_statement_match=vec_id_match & vec_vdate_match & vec_curr_match & vec_amt_match & vec_unmatched & vec_statement & vec_in & np.invert(vec_match)
                    if (np.sum(vec_statement_match)==1)&(np.sum(vec_match)>=1):
                        cnt+=1
                        df.loc[vec_match,'Match']='MATCH '+ str(cnt)+'C'
                        df.loc[vec_statement_match,'Match']='MATCH '+ str(cnt)+'C'
                        for i in df.loc[vec_match].index:
                            matched_list.append(i)
                        for i in df.loc[vec_statement_match].index:
                            matched_list.append(i)
                    else:
                        vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(amt_list[i]-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(amt_list[i]+1)*-1))
                        vec_single_match=vec_id_match & vec_vdate_match & (vec_ref1_match|(vec_cp_match & vec_lnbr)) & vec_unmatched & vec_in & vec_amt_match
                        if (np.sum(vec_single_match)==1):
                            cnt+=1
                            df.loc[pdt_list[i],'Match']='MATCH '+str(cnt)+'C'
                            df.loc[vec_single_match,'Match']='MATCH '+str(cnt)+'C'
                            matched_list.append(pdt_list[i])
                            for i in df.loc[vec_single_match].index:
                                matched_list.append(i)
                       
                            
                            
                            
                        
def match_bond_en(df):
    global cnt
    global matched_list
    id_list=[]
    vdate_list=[]
    label_list=[]
    curr_list=[]
    pdt_list=[i for i, x in enumerate(df['instrument'].tolist()) if str(x).startswith('EN')]
    for i in matched_list:
        if i in pdt_list:
            pdt_list.remove(i)
    p = re.compile(r'(?<=(.){2})')
    ''.join(re.findall(p,'ENf3ev3'))
    for pdt in pdt_list:
        id_list.append(df.loc[pdt,'Set Id'])
        vdate_list.append(df.loc[pdt,'Value Date'])
        label_list.append(''.join(re.findall(p,str(df.loc[pdt,'instrument']))))
        curr_list.append(df.loc[pdt,'Currency'])
    for i in range(len(pdt_list)):
        if pdt_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_curr_match=np.array(df['Currency']==curr_list[i])
            vec_vdate_match=np.array((vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')<=3)
            vec_label_match=np.array(df['instrument'].str.contains(label_list[i],na=False))
            vec_match=vec_id_match & vec_vdate_match & vec_label_match & vec_curr_match & vec_in & vec_unmatched
            net_amt=np.sum(df.loc[vec_match,'SGD Amount (Debit/Credit)'])
            if (abs(net_amt)<10) & (np.sum(vec_match)==1):
                cnt+=1
                df.loc[vec_match,'Match']='MATCH '+ str(cnt)+'D'
                for i in df.loc[vec_match].index:
                    matched_list.append(i)
                
                        



def match_label(df,pdt=('BOND','REPO','EQUI','EST','EQS','EQD')):
    global cnt
    global matched_list
    id_list=[]
    vdate_list=[]
    ref1_list=[]
    amt_list=[]
    p = re.compile(r'[1-9]\d{8}')
    vec_statement=np.array(df['L/S'].str.startswith('S'))
    multiple_dealref_label=list(df.loc[df['Reference 1'].str.startswith(pdt,na=False),'instrument'].unique())
    multiple_dealref=list((df.loc[df['instrument'].isin(multiple_dealref_label)].groupby('instrument',as_index=False)['MX REF'].nunique()>1))
    prod_list=[i for i, x in enumerate(multiple_dealref) if x]
    for i in prod_list:
        if i in matched_list:
            prod_list.remove(i)
    for prod in prod_list:
        id_list.append(df.loc[prod,'Set Id'])
        vdate_list.append(df.loc[prod,'Value Date'])
        ref1_list.append(''.join(re.findall(p,str(df.loc[prod,'Reference 1']))))
        amt_list.append(df.loc[prod,'SGD Amount (Debit/Credit)'])
    for i in range(len(prod_list)):
        if prod_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_vdate_match=np.array((vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')<=3) 
            vec_ref1_match=np.array(df['Reference 1'].str.contains(ref1_list[i],na=False))
            vec_match=vec_id_match & vec_vdate_match & vec_ref1_match & vec_unmatched & vec_in
            net_amt=np.sum(df.loc[vec_match,'SGD Amount (Debit/Credit)'])
            if (net_amt<=10) & (net_amt>=-10) & (np.sum(vec_match)>1):
                    cnt+=1
                    df.loc[vec_match,'Match']='MATCH '+str(cnt)+'E1'
                    for i in df.loc[vec_match].index:
                        matched_list.append(i)
            else:
                vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(net_amt-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(net_amt+1)*-1))
                vec_statement_match=vec_amt_match & vec_id_match & vec_statement & np.invert(vec_match) & vec_unmatched & vec_in
                if (np.sum(vec_match)>1)&(np.sum(vec_statement_match)==1):
                    cnt+=1
                    df.loc[vec_match,'Match']='MATCH '+str(cnt)+'E2'
                    df.loc[vec_statement_match,'Match']='MATCH '+str(cnt)+'E2'
                    for i in df.loc[vec_match].index:
                        matched_list.append(i)
                    for i in df.loc[vec_statement_match].index:
                        matched_list.append(i) 
                else:
                    vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(amt_list[i]-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(amt_list[i]+1)*-1))
                    vec_single_match=vec_id_match & vec_vdate_match & vec_ref1_match & vec_unmatched & vec_in & vec_amt_match
                    if (np.sum(vec_single_match)==1):
                        cnt+=1
                        df.loc[prod_list[i],'Match']='MATCH '+str(cnt)+'E3'
                        df.loc[vec_single_match,'Match']='MATCH '+str(cnt)+'E3'
                        matched_list.append(prod_list[i])
                        for i in df.loc[vec_single_match].index:
                            matched_list.append(i)
                        
    pdt_list=[i for i, x in enumerate(df['Reference 1'].tolist()) if str(x).startswith(pdt)]
    for i in matched_list:
        if i in pdt_list:
            pdt_list.remove(i)
    id_list=[]
    vdate_list=[]
    label_list=[]
    amt_list=[]
    for pdt in pdt_list:
        id_list.append(df.loc[pdt,'Set Id'])
        vdate_list.append(df.loc[pdt,'Value Date'])
        label_list.append(df.loc[pdt,'instrument']) 
        amt_list.append(df.loc[pdt,'SGD Amount (Debit/Credit)'])
    for i in range(len(pdt_list)):
        if pdt_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_vdate_match=np.array((vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')<=3) 
            vec_label_match=np.array(df['instrument']==label_list[i])
            vec_match=vec_id_match & vec_vdate_match & vec_label_match & vec_unmatched & vec_in
            net_amt=np.sum(df.loc[vec_match,'SGD Amount (Debit/Credit)'])
            if (net_amt<=10) & (net_amt>=-10) & (np.sum(vec_match)>1):
                cnt+=1
                df.loc[vec_match,'Match']='MATCH '+str(cnt)+'E4'
                for i in df.loc[vec_match].index:
                    matched_list.append(i)
            else:
                vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(net_amt-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(net_amt+1)*-1))
                vec_statement_match=vec_amt_match & vec_id_match & vec_statement & np.invert(vec_match) & vec_unmatched & vec_in
                if (np.sum(vec_match)>1)&(np.sum(vec_statement_match)==1):
                    cnt+=1
                    df.loc[vec_match,'Match']='MATCH '+str(cnt)+'E5'
                    df.loc[vec_statement_match,'Match']='MATCH '+str(cnt)+'E5'
                    for i in df.loc[vec_match].index:
                        matched_list.append(i)
                    for i in df.loc[vec_statement_match].index:
                        matched_list.append(i)
                else:
                    vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(amt_list[i]-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(amt_list[i]+1)*-1))
                    vec_single_match=vec_id_match & vec_vdate_match & vec_label_match & vec_unmatched & vec_in & vec_amt_match
                    if (np.sum(vec_single_match)==1):
                        cnt+=1
                        df.loc[pdt_list[i],'Match']='MATCH '+str(cnt)+'E6'
                        df.loc[vec_single_match,'Match']='MATCH '+str(cnt)+'E6'
                        matched_list.append(pdt_list[i])
                        for i in df.loc[vec_single_match].index:
                            matched_list.append(i)
                        
def match_brkg(df,pdt='BRKG'):
    global cnt
    global matched_list
    pdt_list=[i for i, x in enumerate(df['Reference 1'].tolist()) if str(x).startswith(pdt)]
    for i in matched_list:
        if i in pdt_list:
            pdt_list.remove(i)
    id_list=[]
    vdate_list=[]
    amt_list=[]
    vec_brkg_bond=np.array(df['Reference 1'].str.startswith('BOND',na=False)) & np.array(df['Reference 2'].str.startswith('BROKERAGE',na=False))
    for pdt in pdt_list:
        id_list.append(df.loc[pdt,'Set Id'])
        vdate_list.append(df.loc[pdt,'Value Date'])
        amt_list.append(df.loc[pdt,'SGD Amount (Debit/Credit)'])
    for i in range(len(pdt_list)):
        if pdt_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_vdate_match=np.array((vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')<=3)
            vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(amt_list[i]-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(amt_list[i]+1)*-1))
            vec_match=vec_id_match & vec_vdate_match & vec_amt_match & vec_brkg_bond & vec_in & vec_unmatched
            if (np.sum(vec_match)==1):
                cnt+=1
                df.loc[pdt_list[i],'Match']='MATCH '+str(cnt)+'F'
                df.loc[vec_match,'Match']='MATCH '+str(cnt)+'F'
                matched_list.append(pdt_list[i])
                for i in df.loc[vec_match].index:
                    matched_list.append(i)
                    
def match_bondbuy(df,pdt='BOND BUY'):
    global cnt
    global matched_list
    pdt_list=[i for i, x in enumerate(df['Reference 1'].tolist()) if str(x).startswith(pdt)]
    for i in matched_list:
        if i in pdt_list:
            pdt_list.remove(i)
    id_list=[]
    vdate_list=[]
    amt_list=[]
    curr_list=[]
    vec_converted=np.array(df['Reference 1']=='CONVERTED FROM U')
    for pdt in pdt_list:
        id_list.append(df.loc[pdt,'Set Id'])
        vdate_list.append(df.loc[pdt,'Value Date'])
        amt_list.append(df.loc[pdt,'SGD Amount (Debit/Credit)'])
        curr_list.append(df.loc[pdt,'Currency'])
    for i in range(len(pdt_list)):
        if pdt_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_vdate_match=np.array((vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')<=3)
            vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(amt_list[i]-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(amt_list[i]+1)*-1))
            vec_curr_match=np.array(df['Currency']==curr_list[i])
            vec_match=vec_id_match & vec_vdate_match & vec_amt_match & vec_converted & vec_curr_match & vec_in & vec_unmatched
            if (np.sum(vec_match)==1):
                cnt+=1
                df.loc[pdt_list[i],'Match']='MATCH '+str(cnt)+'G'
                df.loc[vec_match,'Match']='MATCH '+str(cnt)+'G'
                matched_list.append(pdt_list[i])
                for i in df.loc[vec_match].index:
                    matched_list.append(i)
                

def match_cpntax(df,pdt='CPN TAX'):
    global cnt
    global matched_list
    pdt_list=[i for i, x in enumerate(df['Reference 2'].tolist()) if str(x).startswith(pdt)]
    for i in matched_list:
        if i in pdt_list:
            pdt_list.remove(i)
    id_list=[]
    vdate_list=[]
    curr_list=[]
    amt_list=[]
    ref1_list=[]
    vec_bond1=np.array(df['Reference 1'].str.startswith('BOND',na=False))
    vec_bond2=np.array(df['Reference 2']=='BOND')
    for pdt in pdt_list:
        id_list.append(df.loc[pdt,'Set Id'])
        vdate_list.append(df.loc[pdt,'Value Date'])
        curr_list.append(df.loc[pdt,'Currency'])
        amt_list.append(df.loc[pdt,'SGD Amount (Debit/Credit)'])
        ref1_list.append(df.loc[pdt,'Reference 1'])
    for i in range(len(pdt_list)):
        if pdt_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_vdate_match=np.array((vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')<=3)
            vec_curr_match=np.array(df['Currency']==curr_list[i])
            vec_ref1_match=np.array(df['Reference 1']==ref1_list[i])
            vec_bond_match=vec_id_match & vec_bond2 & vec_ref1_match & vec_curr_match & vec_in & vec_unmatched
            if np.sum(vec_bond_match)==1:
                vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(amt_list[i]-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(amt_list[i]+1)*-1))
                vec_match=vec_id_match & vec_vdate_match & vec_amt_match & vec_curr_match & vec_bond1 & vec_in & vec_unmatched
                if (np.sum(vec_match)==1):
                    cnt+=1
                    df.loc[pdt_list[i],'Match']='MATCH '+str(cnt)+'H'
                    df.loc[vec_bond_match,'Match']='MATCH '+str(cnt)+'H'
                    df.loc[vec_match,'Match']='MATCH '+str(cnt)+'H'
                    matched_list.append(pdt_list[i])
                    for i in df.loc[vec_bond_match].index:
                        matched_list.append(i) 
                    for i in df.loc[vec_match].index:
                        matched_list.append(i)            
            
            
        


def match_flex(df,pdt='FLEX'):
    global cnt
    global matched_list
    id_list=[]
    vdate_list=[]
    ref1_list=[]
    amt_list=[]
    p = re.compile(r'[1-9]\d{8}')
    vec_statement=np.array(df['L/S'].str.startswith('S'))
    multiple_dealref_label=list(df.loc[df['Reference 1'].str.startswith(pdt,na=False),'instrument'].unique())
    multiple_dealref=list((df.loc[df['instrument'].isin(multiple_dealref_label)].groupby('instrument',as_index=False)['MX REF'].nunique()>1))
    prod_list=[i for i, x in enumerate(multiple_dealref) if x]
    for i in matched_list:
        if i in prod_list:
            prod_list.remove(i)
    for prod in prod_list:
        vec_unmatched=np.array(df['Match']==0)
        id_list.append(df.loc[prod,'Set Id'])
        vdate_list.append(df.loc[prod,'Value Date'])
        ref1_list.append(''.join(re.findall(p,str(df.loc[prod,'Reference 1']))))
        amt_list.append(df.loc[prod,'SGD Amount (Debit/Credit)'])
    for i in range(len(prod_list)):
        if prod_list[i] in matched_list:
            continue
        else:
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_vdate_match=np.array((vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')<=8) 
            vec_ref1_match=np.array(df['Reference 1'].str.contains(ref1_list[i],na=False))
            vec_match=vec_id_match & vec_vdate_match & vec_ref1_match & vec_unmatched & vec_in
            net_amt=np.sum(df.loc[vec_match,'SGD Amount (Debit/Credit)'])
            if (net_amt<=10) & (net_amt>=-10) & (np.sum(vec_match)>1):
                    cnt+=1
                    df.loc[vec_match,'Match']='MATCH '+str(cnt)+'I'
                    for i in df.loc[vec_match].index:
                        matched_list.append(i)
            else:
                vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(net_amt-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(net_amt+1)*-1))
                vec_statement_match=vec_amt_match & vec_id_match & vec_statement & vec_unmatched & vec_in
                if (np.sum(vec_match)>=1)&(np.sum(vec_statement_match)==1):
                    cnt+=1
                    df.loc[vec_match,'Match']='MATCH '+str(cnt)+'I'
                    df.loc[vec_statement_match,'Match']='MATCH '+str(cnt)+'I'
                    for i in df.loc[vec_match].index:
                        matched_list.append(i)
                    for i in df.loc[vec_statement_match].index:
                        matched_list.append(i)   
                else:
                    vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(amt_list[i]-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(amt_list[i]+1)*-1))
                    vec_single_match=vec_id_match & vec_vdate_match & vec_ref1_match & vec_unmatched & vec_in & vec_amt_match
                    if (np.sum(vec_single_match)==1):
                        cnt+=1
                        df.loc[prod_list[i],'Match']='MATCH '+str(cnt)+'I'
                        df.loc[vec_single_match,'Match']='MATCH '+str(cnt)+'I'
                        matched_list.append(prod_list[i])
                        for i in df.loc[vec_single_match].index:
                            matched_list.append(i)
                    
    pdt_list=[i for i, x in enumerate(df['Reference 1'].tolist()) if str(x).startswith(pdt)]
    for i in matched_list:
        if i in pdt_list:
            pdt_list.remove(i)
    id_list=[]
    vdate_list=[]
    label_list=[]
    amt_list=[]
    for pdt in pdt_list:
        id_list.append(df.loc[pdt,'Set Id'])
        vdate_list.append(df.loc[pdt,'Value Date'])
        label_list.append(df.loc[pdt,'instrument']) 
        amt_list.append(df.loc[pdt,'SGD Amount (Debit/Credit)'])
    for i in range(len(pdt_list)):
        if pdt_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_vdate_match=np.array((vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')<=8) 
            vec_label_match=np.array(df['instrument']==label_list[i])
            vec_match=vec_id_match & vec_vdate_match & vec_label_match & vec_unmatched & vec_in
            net_amt=np.sum(df.loc[vec_match,'SGD Amount (Debit/Credit)'])
            if (net_amt<=10) & (net_amt>=-10) & (np.sum(vec_match)>1):
                cnt+=1
                df.loc[vec_match,'Match']='MATCH '+str(cnt)+'J'
                for i in df.loc[vec_match].index:
                    matched_list.append(i)
            else:
                vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(net_amt-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(net_amt+1)*-1))
                vec_statement_match=vec_amt_match & vec_id_match & vec_unmatched & vec_statement & vec_in
                if (np.sum(vec_match)>=1)&(np.sum(vec_statement_match)==1):
                    cnt+=1
                    df.loc[vec_match,'Match']='MATCH '+str(cnt)+'J'
                    df.loc[vec_statement_match,'Match']='MATCH '+str(cnt)+'J'
                    for i in df.loc[vec_match].index:
                        matched_list.append(i)
                    for i in df.loc[vec_statement_match].index:
                        matched_list.append(i)
                else:
                    vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(amt_list[i]-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(amt_list[i]+1)*-1))
                    vec_single_match=vec_id_match & vec_vdate_match & vec_label_match & vec_unmatched & vec_in & vec_amt_match
                    if (np.sum(vec_single_match)==1):
                        cnt+=1
                        df.loc[pdt_list[i],'Match']='MATCH '+str(cnt)+'J'
                        df.loc[vec_single_match,'Match']='MATCH '+str(cnt)+'J'
                        matched_list.append(pdt_list[i])
                        for i in df.loc[vec_single_match].index:
                            matched_list.append(i)


def match_ca(df,pdt='CA'):
    global cnt 
    global matched_list        
    pdt_list=[i for i, x in enumerate(df['Reference 1']) if ((str(x).startswith(pdt)) & (('(' in str(x))==0))]
    for i in matched_list:
        if i in pdt_list:
            pdt_list.remove(i)
    id_list=[]
    vdate_list=[]
    ref1_list=[]
    curr_list=[]
    vec_ops=np.array(df['Business Entity Description'].str.contains('Operations',na=False))
    for pdt in pdt_list:
        id_list.append(df.loc[pdt,'Set Id'])
        vdate_list.append(df.loc[pdt,'Value Date'])
        curr_list.append(df.loc[pdt,'Currency'])
        ref1_list.append(str(df.loc[pdt,'Reference 1'])[:15])
    for i in range(len(pdt_list)):
        if pdt_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_vdate_match=np.array((vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')<=5)
            vec_curr_match=np.array(df['Currency']==curr_list[i])
            vec_ref1_match=np.array(df['Reference 1'].str.contains(ref1_list[i],na=False))
            vec_match=vec_id_match & vec_vdate_match & vec_ref1_match & vec_curr_match & vec_in & vec_unmatched
            net_amt=np.sum(df.loc[vec_match,'SGD Amount (Debit/Credit)'])
            vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(net_amt-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(net_amt+1)*-1))
            vec_ops_match=vec_id_match & vec_vdate_match & vec_ops & vec_curr_match & vec_amt_match & vec_in & vec_unmatched
            net_amt=np.sum(df.loc[vec_match,'SGD Amount (Debit/Credit)'])
            if (np.sum(vec_match)>=1) & (np.sum(vec_ops_match)==1):
                cnt+=1
                df.loc[vec_match,'Match']='MATCH '+ str(cnt)+'K'
                df.loc[vec_ops_match,'Match']='MATCH '+ str(cnt)+'K'
                for i in df.loc[vec_match].index:
                    matched_list.append(i)
                for i in df.loc[vec_ops_match].index:
                    matched_list.append(i)
    
    



def match_irs(df,pdt='IRS'):
    global cnt
    global matched_list         
    pdt_list=[i for i, x in enumerate(df['Reference 1']) if str(x).startswith(pdt)]
    for i in matched_list:
        if i in pdt_list:
            pdt_list.remove(i)
    vec_irs=np.array(df['Reference 1'].str.startswith('IRS',na=False))
    id_list=[]
    vdate_list=[]
    ref1_list=[]
    cp_list=[]
    curr_list=[]
    amt_list=[]
    p=re.compile(r'.+/s/s')
    for pdt in pdt_list:
        id_list.append(df.loc[pdt,'Set Id'])
        vdate_list.append(df.loc[pdt,'Value Date'])
        curr_list.append(df.loc[pdt,'Currency'])
        ref1_list.append(df.loc[pdt,'Reference 1'])
        cp_list.append(''.join(re.findall(p,str(df.loc[pdt,'Reference 4']))))
        amt_list.append(df.loc[pdt,'SGD Amount (Debit/Credit)'])
    for i in range(len(pdt_list)):
        if pdt_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_vdate_match=np.array((vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')<=5)
            vec_curr_match=np.array(df['Currency']==curr_list[i])     
            vec_ref1_match=np.array(df['Reference 1']==ref1_list[i])
            vec_cp_match=np.array(df['Reference 4'].str.contains(cp_list[i],na=False))
            vec_match=vec_id_match & vec_vdate_match & vec_ref1_match & vec_curr_match & vec_unmatched & vec_in
            net_amt=np.sum(df.loc[vec_match,'SGD Amount (Debit/Credit)'])
            vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(net_amt-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(net_amt+1)*-1))
            if (np.sum(vec_match)>=1) & (net_amt<=10) & (net_amt>=-10):
                cnt+=1
                df.loc[vec_match,'Match']='MATCH '+ str(cnt)+'L'
                for i in df.loc[vec_match].index:
                    matched_list.append(i) 
            else:
                vec_statement_match=vec_id_match & vec_vdate_match & vec_curr_match & vec_amt_match & vec_unmatched & vec_in
                if (np.sum(vec_match)>=1) & (np.sum(vec_statement_match)==1):
                    cnt+=1
                    df.loc[vec_match,'Match']='MATCH '+ str(cnt)+'L'
                    df.loc[vec_statement_match,'Match']='MATCH '+ str(cnt)+'L'
                    for i in df.loc[vec_match].index:
                        matched_list.append(i)
                    for i in df.loc[vec_statement_match].index:
                        matched_list.append(i)
                else:
                    vec_match=vec_id_match & vec_vdate_match & vec_irs & vec_cp_match & vec_curr_match & vec_unmatched & vec_in
                    net_amt=np.sum(df.loc[vec_match,'SGD Amount (Debit/Credit)'])
                    if (np.sum(vec_match)>=1) & (net_amt<=10) & (net_amt>=-10):
                        cnt+=1
                        df.loc[vec_match,'Match']='MATCH '+ str(cnt)+'L'
                        for i in df.loc[vec_match].index:
                            matched_list.append(i) 
                    else:
                        vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(net_amt-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(net_amt+1)*-1))
                        if (np.sum(vec_match)>=1) & (net_amt<=1) & (net_amt>=-1):
                            cnt+=1
                            df.loc[vec_match,'Match']='MATCH '+ str(cnt)+'L'
                            for i in df.loc[vec_match].index:
                                matched_list.append(i)
                            for i in df.loc[vec_statement_match].index:
                                matched_list.append(i)
                        else:
                            vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(amt_list[i]-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(amt_list[i]+1)*-1))
                            vec_single_match=vec_id_match & vec_vdate_match & vec_ref1_match & vec_unmatched & vec_in & vec_amt_match
                            if (np.sum(vec_single_match)==1):
                                cnt+=1
                                df.loc[pdt_list[i],'Match']='MATCH '+str(cnt)+'L'
                                df.loc[vec_single_match,'Match']='MATCH '+str(cnt)+'L'
                                matched_list.append(pdt_list[i])
                                for i in df.loc[vec_single_match].index:
                                    matched_list.append(i)
                        
                    
def match_cms(df,pdt='CMS'):
    global cnt
    global matched_list
    pdt_list=[i for i, x in enumerate(df['Reference 1'].tolist()) if str(x).startswith(pdt)]
    for i in matched_list:
        if i in pdt_list:
            pdt_list.remove(i)
    id_list=[]
    vdate_list=[]
    amt_list=[]
    matched_list=[]
    vec_statement=np.array(df['L/S'].str.startswith('S'))
    for pdt in pdt_list:
        id_list.append(df.loc[pdt,'Set Id'])
        vdate_list.append(df.loc[pdt,'Value Date'])
        amt_list.append(df.loc[pdt,'SGD Amount (Debit/Credit)'])
    for i in range(len(pdt_list)):
        if pdt_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            net_amt=df.loc[pdt_list[i],'SGD Amount (Debit/Credit)']
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_vdate_match=np.array((vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')<=3)
            vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(net_amt-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(net_amt+1)*-1))
            vec_match=vec_id_match & vec_vdate_match & vec_statement & vec_amt_match & vec_unmatched & vec_in
            if (np.sum(vec_match)==1):
                cnt+=1
                df.loc[pdt_list[i],'Match']='MATCH '+str(cnt)+'M'
                df.loc[vec_match,'Match']='MATCH '+str(cnt)+'M'
                matched_list.append(pdt_list[i])
                for i in df.loc[vec_match].index:
                    matched_list.append(i)



def match_smp(df,pdt='SMP'):
    global cnt
    global matched_list
    pdt_list=[i for i, x in enumerate(df['Reference 1'].tolist()) if str(x).startswith(pdt)]
    for i in matched_list:
        if i in pdt_list:
            pdt_list.remove(i)
    id_list=[]
    vdate_list=[]
    vec_smp=np.array(df['Reference 1'].str.startswith('SMP',na=False))
    vec_statement=np.array(df['L/S'].str.startswith('S'))
    for pdt in pdt_list:
        id_list.append(df.loc[pdt,'Set Id'])
        vdate_list.append(df.loc[pdt,'Value Date'])
    for i in range(len(pdt_list)):
        if pdt_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_vdate_match=np.array(abs(vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')<=3)
            vec_match=vec_id_match & vec_vdate_match & vec_smp & vec_in & vec_unmatched
            net_amt=np.sum(df.loc[vec_match,'SGD Amount (Debit/Credit)']) 
            if (net_amt<=10) & (net_amt>=-10) & (np.sum(vec_match)>1):
                cnt+=1
                df.loc[vec_match,'Match']='MATCH '+str(cnt)+'N'
                for i in df.loc[vec_match].index:
                    matched_list.append(i)
            else:
                vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(net_amt-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(net_amt+1)*-1))
                vec_sd_match=vec_id_match & vec_vdate_match & vec_statement & vec_amt_match & vec_in & vec_unmatched
                sd_amt=np.sum(df.loc[vec_sd_match,'SGD Amount (Debit/Credit)'])
                diff=net_amt+sd_amt
                if (diff<=1)&(diff>=-1):
                        cnt+=1
                        df.loc[vec_match,'Match']='MATCH '+str(cnt)+'N'
                        df.loc[vec_sd_match,'Match']='MATCH '+str(cnt)+'N'
                        for i in df.loc[vec_match].index:
                            matched_list.append(i)
                        for i in df.loc[vec_sd_match].index:
                            matched_list.append(i)


def match_cd(df,pdt='CD'):
    global cnt
    global matched_list
    pdt_list=[i for i, x in enumerate(df['Reference 1'].tolist()) if str(x).startswith(pdt)]
    for i in matched_list:
        if i in pdt_list:
            pdt_list.remove(i)
    id_list=[]
    amt_list=[]
    vdate_list=[]
    curr_list=[]
    vec_cd=np.array(df['Reference 1'].str.startswith('CD',na=False))
    vec_cvt=np.array(df['Reference 1'].str.startswith('CVT',na=False))
    vec_statement=np.array(df['L/S'].str.startswith('S'))
    for pdt in pdt_list:
        id_list.append(df.loc[pdt,'Set Id'])
        amt_list.append(df.loc[pdt,'SGD Amount (Debit/Credit)'])
        vdate_list.append(df.loc[pdt,'Value Date'])
        curr_list.append(df.loc[pdt,'Currency'])
    for i in range(len(pdt_list)):
        if pdt_list[i] in matched_list:
            continue
        else:
            net_amt=df.loc[pdt_list[i],'SGD Amount (Debit/Credit)']
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_curr_match=np.array(df['Currency']==curr_list[i])
            vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(net_amt-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(net_amt+1)*-1))
            vec_vdate_match=np.array(abs(vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')<=5)
            vec_match=vec_id_match & vec_vdate_match & vec_curr_match & vec_amt_match & vec_cd & vec_unmatched & vec_in
            if (np.sum(vec_match)==1):
                cnt+=1
                df.loc[pdt_list[i],'Match']='MATCH '+ str(cnt)+'O'
                df.loc[vec_match,'Match']='MATCH '+ str(cnt)+'O'
                matched_list.append(pdt_list[i])
                for i in df.loc[vec_match].index:
                    matched_list.append(i)
            else:
                vec_cvt_match=vec_id_match & vec_vdate_match & vec_curr_match & vec_amt_match & vec_cvt & vec_unmatched & vec_in
                if (np.sum(vec_match)==0)&(np.sum(vec_cvt_match)==1):
                    cnt+=1
                    df.loc[pdt_list[i],'Match']='MATCH '+ str(cnt)+'O'
                    df.loc[vec_cvt_match,'Match']='MATCH '+ str(cnt)+'O'
                    matched_list.append(pdt_list[i])
                    for i in df.loc[vec_cvt_match].index:
                        matched_list.append(i)
                else:
                    vec_final_match=vec_id_match & vec_vdate_match & vec_curr_match & vec_amt_match & vec_unmatched & vec_statement & vec_in
                    if (np.sum(vec_match)==0)&(np.sum(vec_final_match)==1):
                        cnt+=1
                        df.loc[pdt_list[i],'Match']='MATCH '+ str(cnt)+'O'
                        df.loc[vec_final_match,'Match']='MATCH '+ str(cnt)+'O'
                        matched_list.append(pdt_list[i])
                        for i in df.loc[vec_final_match].index:
                            matched_list.append(i)
                            
def match_cs(df,pdt='CS'):
    global cnt
    global matched_list
    pdt_list=[i for i, x in enumerate(df['Reference 1'].tolist()) if str(x).startswith(pdt)]
    for i in matched_list:
        if i in pdt_list:
            pdt_list.remove(i)
    id_list=[]
    amt_list=[]
    vdate_list=[]
    curr_list=[]
    ref1_list=[]
    vec_statement=np.array(df['L/S'].str.startswith('S'))
    for pdt in pdt_list:
        id_list.append(df.loc[pdt,'Set Id'])
        amt_list.append(df.loc[pdt,'SGD Amount (Debit/Credit)'])
        vdate_list.append(df.loc[pdt,'Value Date'])
        curr_list.append(df.loc[pdt,'Currency'])
        ref1_list.append(df.loc[pdt,'Reference 1'])
    for i in range(len(pdt_list)):
        if pdt_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_curr_match=np.array(df['Currency']==curr_list[i])
            vec_ref1_match=np.array(df['Reference 1']==ref1_list[i])
            net_amt=np.sum(df.loc[pdt_list[i],'SGD Amount (Debit/Credit)'])
            vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(net_amt-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(net_amt+1)*-1))
            vec_vdate_match=np.array(abs(vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')<=5)
            vec_statement_match=vec_id_match & vec_vdate_match & vec_curr_match & vec_amt_match & vec_unmatched & vec_statement & vec_in
            if (np.sum(vec_statement_match)==1):
                cnt+=1
                df.loc[pdt_list[i],'Match']='MATCH '+ str(cnt)+'P'
                df.loc[vec_statement_match,'Match']='MATCH '+ str(cnt)+'P'
                matched_list.append(pdt_list[i])
                for i in df[vec_statement_match].index:
                    matched_list.append(i)
            else:
                vec_match=vec_id_match & vec_vdate_match & vec_curr_match & vec_unmatched & vec_ref1_match
                net_amt=np.sum(df.loc[vec_match,'SGD Amount (Debit/Credit)'])
                vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(net_amt-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(net_amt+1)*-1))
                vec_statement_match=vec_id_match & vec_vdate_match & vec_curr_match & vec_amt_match & vec_unmatched & vec_statement & vec_in
                if (np.sum(vec_match)>1)&(np.sum(vec_statement_match)==1):
                    cnt+=1
                    df.loc[vec_match,'Match']='MATCH '+ str(cnt)+'P'
                    df.loc[vec_statement_match,'Match']='MATCH '+ str(cnt)+'P'
                    for i in df[vec_match].index:
                        matched_list.append(i)
                    for i in df[vec_statement_match].index:
                        matched_list.append(i)



def match_fxd(df,pdt='FXD'):
    global cnt
    global matched_list
    pdt_list=[i for i, x in enumerate(df['Reference 1'].tolist()) if str(x).startswith(pdt)]
    for i in matched_list:
        if i in pdt_list:
            pdt_list.remove(i)
    id_list=[]
    vdate_list=[]
    curr_list=[]
    cp_list=[]
    ref1_list=[]
    amt_list=[]
    vec_fxd=np.array(df['Reference 1'].str.startswith('FXD',na=False))
    vec_statement=np.array(df['L/S'].str.startswith('S'))
    for pdt in pdt_list:
        id_list.append(df.loc[pdt,'Set Id'])
        vdate_list.append(df.loc[pdt,'Value Date'])
        curr_list.append(df.loc[pdt,'Currency'])
        ref1_list.append(str(df.loc[pdt,'Reference 1'])[:15])
        cp_list.append(str(df.loc[pdt,'Reference 4'])[:12])
        amt_list.append(df.loc[pdt,'SGD Amount (Debit/Credit)'])
    for i in range(len(pdt_list)):
        if pdt_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_curr_match=np.array(df['Currency']==curr_list[i])
            vec_ref1_match=np.array(df['Reference 1'].str.contains(ref1_list[i],na=False))
            vec_vdate_match=np.array(abs(vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')<=1)
            vec_cp_match=np.array(df['Reference 4'].str.contains(cp_list[i],na=False))
            vec_match=vec_id_match & vec_vdate_match & vec_curr_match & vec_ref1_match & vec_unmatched & vec_in
            net_amt=np.sum(df.loc[vec_match,'SGD Amount (Debit/Credit)'])
            if (np.sum(vec_match)>=2) & (net_amt<=1) & (net_amt>=-1):
                cnt+=1
                df.loc[vec_match,'Match']='MATCH '+ str(cnt)+'Q'
                for i in df[vec_match].index:
                        matched_list.append(i)
            else:
                vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(net_amt-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(net_amt+1)*-1))
                vec_statement_match=vec_id_match & vec_curr_match & vec_amt_match & vec_statement & vec_unmatched & vec_in
                if (np.sum(vec_statement_match)==1):
                    cnt+=1
                    df.loc[vec_match,'Match']='MATCH '+ str(cnt)+'Q'
                    for i in df[vec_match].index:
                        matched_list.append(i)
                    df.loc[vec_statement_match,'Match']='MATCH '+ str(cnt)+'Q'
                    for i in df[vec_statement_match].index:
                        matched_list.append(i)
                else:  
                    vec_cp_match=vec_id_match & vec_vdate_match & vec_curr_match & vec_amt_match & vec_fxd & vec_cp_match & vec_unmatched & vec_in
                    net_amt=np.sum(df.loc[vec_cp_match,'SGD Amount (Debit/Credit)'])
                    if (np.sum(vec_cp_match)>=2) & (net_amt<=1) & (net_amt>=-1):
                        cnt+=1
                        df.loc[vec_cp_match,'Match']='MATCH '+ str(cnt)+'Q'
                        for i in df[vec_cp_match].index:
                            matched_list.append(i)
                    else:
                        vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(amt_list[i]-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(amt_list[i]+1)*-1))
                        vec_single_match=vec_id_match & vec_vdate_match & vec_ref1_match & vec_unmatched & vec_in
                        if np.sum(vec_single_match==1):
                            cnt+=1
                            df.loc[pdt_list[i],'Match']='MATCH '+str(cnt)+'Q'
                            df.loc[vec_single_match,'Match']='MATCH '+str(cnt)+'Q'
                            matched_list.append(pdt_list[i])
                            for i in df.loc[vec_single_match].index:
                                matched_list.append(i)

def match_rate(df,pdt='RATE'):
    global cnt
    global matched_list
    id_list=[]
    vdate_list=[]
    curr_list=[]
    amt_list=[]
    pdt_list=[i for i, x in enumerate(df['Reference 1'].tolist()) if str(x).startswith('RATE')]
    for i in matched_list:
        if i in pdt_list:
            pdt_list.remove(i)
    vec_rtn_adj=np.array(df['Reference 1'].str.startswith('RTN ADJ',na=False))
    for pdt in pdt_list:
        id_list.append(df.loc[pdt,'Set Id'])
        vdate_list.append(df.loc[pdt,'Value Date'])
        amt_list.append(df.loc[pdt,'SGD Amount (Debit/Credit)'])
        curr_list.append(df.loc[pdt,'Currency'])
    for i in range(len(pdt_list)):
        if pdt_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_curr_match=np.array(df['Currency']==curr_list[i])
            vec_vdate_match=np.array((vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')<=3)
            vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(amt_list[i]-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(amt_list[i]+1)*-1))
            vec_match=vec_id_match & vec_vdate_match & vec_amt_match & vec_curr_match & vec_rtn_adj & vec_in& vec_unmatched
            if (np.sum(vec_match)==1):
                cnt+=1
                df.loc[pdt_list[i],'Match']='MATCH '+ str(cnt)+'R'
                df.loc[vec_match,'Match']='MATCH '+ str(cnt)+'R'
                matched_list.append(pdt_list[i])
                for i in df.loc[vec_match].index:
                    matched_list.append(i)
                    
def match_swap(df,pdt='SWAP'):
    global cnt
    global matched_list
    pdt_list=[i for i, x in enumerate(df['Reference 1']) if str(x).startswith(pdt)]
    for i in matched_list:
        if i in pdt_list:
            pdt_list.remove(i)
    id_list=[]
    ref1_list=[]
    vdate_list=[]
    id_list=[]
    vdate_list=[]
    curr_list=[]
    vec_statement=np.array(df['L/S'].str.startswith('S'))
    vec_swap=np.array(df['Reference 1'].str.startswith('SWAP')).astype('bool')
    for pdt in pdt_list:
        id_list.append(df.loc[pdt,'Set Id'])
        vdate_list.append(df.loc[pdt,'Value Date'])
        curr_list.append(df.loc[pdt,'Currency'])
        ref1_list.append(df.loc[pdt,'Reference 1'])
    for i in range(len(pdt_list)):
        if pdt_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_vdate_match=np.array(df['Value Date']==vdate_list[i])
            vec_curr_match=np.array(df['Currency']==curr_list[i])
            vec_ref1_match=np.array(df['Reference 1']==ref1_list[i])
            vec_match=vec_id_match & vec_vdate_match & vec_curr_match & vec_ref1_match & vec_in & vec_unmatched
            net_amt=np.sum(df.loc[vec_match,'SGD Amount (Debit/Credit)'])
            if (net_amt<10) & (net_amt>-10) & (np.sum(vec_match)>1):
                cnt+=1
                df.loc[vec_match,'Match']='MATCH '+ str(cnt)+'S'
                for i in df.loc[vec_match].index:
                    matched_list.append(i)
            else:
                vec_amt_match=np.array((df['SGD Amount (Debit/Credit)']<=(net_amt-1)*-1)&(df['SGD Amount (Debit/Credit)']>=(net_amt+1)*-1))
                vec_statement_match=vec_amt_match & vec_vdate_match & vec_curr_match & vec_statement & vec_unmatched & vec_swap & vec_in
                if (np.sum(vec_statement_match)==1):
                    cnt+=1
                    df.loc[vec_match,'Match']='MATCH '+ str(cnt)+'S'
                    df.loc[vec_statement_match,'Match']='MATCH '+ str(cnt)+'S'
                    for i in df.loc[vec_match].index:
                        matched_list.append(i)
                    for i in df.loc[vec_statement_match].index:
                        matched_list.append(i)


def match_strat(df,pdt=('FLEX','BOND','EQS','EQUI','ESTC','LNBR')):
    global cnt
    global matched_list
    id_list=[]
    vdate_list=[]
    stra_list=[]
    #vec_cd=np.array(df['Reference 1'].str.startswith('CD',na=False))
    prod_list=[i for i, x in enumerate(df['Reference 1'].tolist()) if str(x).startswith(pdt)]
    for i in prod_list:
        if i in matched_list:
            prod_list.remove(i)
    for prod in prod_list:
        id_list.append(df.loc[prod,'Set Id'])
        vdate_list.append(df.loc[prod,'Value Date'])
        stra_list.append(df.loc[prod,'strategy'])
  
    for i in range(len(prod_list)):
        if prod_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_refmatch=np.array(df['Reference 1'].str.startswith(pdt,na=False))
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_vdate_match=np.array((vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')<=3) 
            vec_stra_match=np.array(df['strategy']==stra_list[i]) & np.array(df['strategy'].str.len()>1)
            vec_match=vec_id_match & vec_vdate_match & vec_stra_match & vec_unmatched &vec_refmatch
            net_amt=np.sum(df.loc[vec_match,'SGD Amount (Debit/Credit)'])
            if (net_amt<=10) & (net_amt>=-10) & (np.sum(vec_match)>1):
                    cnt+=1
                    df.loc[vec_match,'Match']='MATCH '+str(cnt)+'T'
                    for i in df.loc[vec_match].index:
                        matched_list.append(i)
def match_bond(df):
    global cnt
    global matched_list
    id_list=[]
    vdate_list=[]
    amt_list=[]
    
    vec_bond=np.array(df['Reference 1'].str.startswith('BOND',na=False)) & np.array(df['Reference 4'].str.contains('COUPON|NOM_MD',na=False)==False)  &np.array(df['L/S'].str.startswith('L'))
    prod_list=[i for i, x in enumerate(vec_bond) if x ]

    for i in prod_list:
        if i in matched_list:
            prod_list.remove(i)
    for prod in prod_list:
        id_list.append(df.loc[prod,'Set Id'])
        vdate_list.append(df.loc[prod,'Value Date'])
        amt_list.append(df.loc[prod,'Original CCY Amount (Debit/Credit)'])

    for i in range(len(prod_list)):
        if prod_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_vdate_match=np.array((vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')==0) 
            vec_ref_match=np.array(df['Reference 1'].str.startswith('BOND',na=False))   
            vec_amt_match=np.array((df['Original CCY Amount (Debit/Credit)']<=(amt_list[i]-1)*-1)&(df['Original CCY Amount (Debit/Credit)']>=(amt_list[i]+1)*-1))
            vec_match=vec_unmatched&vec_id_match & vec_vdate_match & vec_ref_match &  vec_amt_match
            if  (np.sum(vec_match)==1):
                    cnt+=1
                    df.loc[vec_match,'Match']='MATCH '+str(cnt)+'A'
                    df.loc[prod_list[i],'Match']='MATCH '+str(cnt)+'A'
                    matched_list.append(prod_list[i])
                    for i in df.loc[vec_match].index:
                        matched_list.append(i)
                        
def match_isin(df):
    global cnt
    global matched_list
    id_list=[]
    vdate_list=[]
    amt_list=[]
    isin_list=[]
    p = re.compile(r'XS[1-9]\d{9}')
    vec_isin=np.array(df['Reference 1'].str.contains('XS',na=False))  &np.array(df['L/S'].str.startswith('S'))
    prod_list=[i for i, x in enumerate(vec_isin) if x ]

    for i in prod_list:
        if i in matched_list:
            prod_list.remove(i)
    for prod in prod_list:
        id_list.append(df.loc[prod,'Set Id'])
        vdate_list.append(df.loc[prod,'Value Date'])
        #amt_list.append(df.loc[prod,'Original CCY Amount (Debit/Credit)'])
        isin_list.append(''.join(re.findall(p,str(df.loc[prod,'Reference 1']))))
    for i in range(len(prod_list)):
        if prod_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_vdate_match=np.array((vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')==0) 
            vec_isin_match=np.array(df['Reference 1'].str.contains(isin_list[i],na=False))     

            vec_match=vec_id_match & vec_vdate_match & vec_unmatched &  vec_isin_match
            net_amt=np.sum(df.loc[vec_match,'Original CCY Amount (Debit/Credit)'])
            if (net_amt<=1) & (net_amt>=-1) & (np.sum(vec_match)>1):
                    cnt+=1
                    df.loc[vec_match,'Match']='MATCH '+str(cnt)+'IS'
                    for i in df.loc[vec_match].index:
                        matched_list.append(i)
                        
def match_cpn(df):
    global cnt
    global matched_list
    id_list=[]
    vdate_list=[]
    inst_list=[]
    amt_list=[]
    isin_list=[]
    cpn_amt=[]
    mf_list=[]
    sid_list=[]
    p = re.compile(r'XS[1-9]\d{9}')
    vec_isin=np.array(df['Reference 1'].str.contains('XS',na=False))  &np.array(df['L/S'].str.startswith('S'))
    vec_cpn=np.array(df['Reference 1'].str.startswith('BOND',na=False))&np.array(df['Reference 4'].str.contains('COUPON',na=False))
    
    
    prod_list=[i for i, x in enumerate(vec_cpn) if x ]
    for prod in prod_list:
        id_list.append(df.loc[prod,'Set Id'])
        vdate_list.append(df.loc[prod,'Value Date'])
        inst_list.append(df.loc[prod,'instrument'])
    
            
    stmt_list=[i for i, x in enumerate(vec_isin) if x ]
    for stmt in stmt_list:
        mf_list.append(df.loc[stmt,'MX REF'])  
        sid_list.append(df.loc[stmt,'Set Id'])
        isin_list.append(''.join(re.findall(p,str(df.loc[stmt,'Reference 1']))))
    
    for i in range(len(prod_list)):
        if prod_list[i] in matched_list:
            continue
        else:
            vec_unmatched=np.array(df['Match']==0)
            vec_id_match=np.array(df['Set Id']==id_list[i])
            vec_vdate_match=np.array((vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')==0) 
            vec_inst_match=np.array(df['instrument']==inst_list[i])
            vec_match=vec_id_match & vec_vdate_match & vec_unmatched & vec_inst_match
            net_amt=np.sum(df.loc[vec_match,'Original CCY Amount (Debit/Credit)'])
            cpn_amt.append(net_amt)
            for j in range(len(stmt_list)):
                    if stmt_list[j] in matched_list:
                        continue
                    else:
                        vec_st_unmatched=np.array(df['Match']==0)
                        #vec_st_id_match=np.array(df['Set Id']==id_list[i])
                        #vec_st_vdate_match=np.array((vdate_list[i]-df['Value Date']) /np.timedelta64(1,'D')==0) 
                        vec_st_mf_match = np.array(df['MX REF']==mf_list[j])
                        vec_st_match=vec_st_unmatched&vec_id_match&vec_vdate_match&vec_st_mf_match
                        stmt_amt= np.sum(df.loc[vec_st_match,'Original CCY Amount (Debit/Credit)'])
                 #st_amt.append(stmt_amt)
                        if net_amt + stmt_amt ==0:
                            cnt+=1
                            df.loc[vec_match,'Match']='MATCH '+str(cnt)+'CP'
                            df.loc[vec_st_match,'Match']='MATCH '+str(cnt)+'CP'
                            for i in df.loc[vec_match].index:
                                 matched_list.append(i)
                            for i in df.loc[vec_st_match].index:
                                 matched_list.append(i)
            
                  
########################################################################################################
#              Create function for aging, locate excel column                                          #                                                             #
#                                                                                                      #  
########################################################################################################              
 
def aging(x):
    try:
        x=int(x[:2])
        if x<6:
            return '1-5 Days'
        elif x<16:
            return '6-15 Days'
        elif x<31:
            return '16-30 Days'
        elif x<61:
            return '31-60 Days'
        elif x<91:
            return '61-90 Days'
        else:
            return '91-180 Days'
    except ValueError:
        return '>180 Days'
    
def find_excel_pos(df,col):
    input=df.columns.get_loc(col)
    if input>26:
        first=int(input/26-1)
        second=int(input%26)
        output=chr(97+first).upper()+chr(97+second).upper()
    else:
        output=chr(97+input).upper()
    return output
               
########################################################################################################
#              Execute matching function                                                               #                                                             #
#                                                                                                      #  
########################################################################################################    
    
match_bond(df)
match_isin(df)
match_cpn(df)    
match_brkg(df)
match_cpntax(df)
match_bond_en(df)
match_label(df)
match_barcactual(df)
match_bondbuy(df)
match_trafcomm(df)
match_cs(df)
match_smp(df)
match_flex(df)
match_lnbr(df)
match_cd(df)
match_cms(df)
match_ca(df)
match_irs(df)
match_rate(df)
match_swap(df)
match_fxd(df)
match_strat(df)

########################################################################################################
#              Get rid of invalid matches                                                              #                                                             #
#                                                                                                      #  
########################################################################################################              

#get rid of single small change matches
poor_matches=(df.groupby('Match').size()==1).to_dict()

for i in poor_matches:
    if (poor_matches[i]):
        df.loc[(df['Match']==i),'Match']=0

#remove matches that do not net off
invalid_matches=(pd.DataFrame(df.groupby('Match')['SGD Amount (Debit/Credit)'].sum()>10)|pd.DataFrame(df.groupby('Match')['SGD Amount (Debit/Credit)'].sum()<-10)).to_dict()['SGD Amount (Debit/Credit)']

for i in invalid_matches:
    if (invalid_matches[i]):
        df.loc[(df['Match']==i),'Match']=0

########################################################################################################
#              Get info from previous day data                                                         #                                                             #
#              Create new breaks column                                                                #  
########################################################################################################  

df['unicode']=df[unicode].astype(str).apply(''.join,axis=1)

df=df.merge(df_prev,how='left',on='unicode')
df.fillna('',inplace=True)
new_break=list(set(df.unicode)-set(df_prev.unicode))

df['New']=df['unicode'].apply(lambda x:'Yes' if x in new_break else 'No')

########################################################################################################
#              Save temp file                                                                          #                                                             #
#                                                                                                      #  
########################################################################################################    


df_prev.to_excel(r'GL Breaks/Nostro/Output/dfprev.xlsx')
df.to_excel(r'GL Breaks/Nostro/Output/dfcur.xlsx')

########################################################################################################
#              Sub-Team Assignment Logic                                                               #                                                             #
#                                                                                                      #  
########################################################################################################  
vec_team=np.array(df['Sub-Team']=='')
        
ref4_dict={'ELN':'Notes','EQS':'Equity Complex','DVCO':'Collateral','COL':'Collateral','SS0':'Bonds','ILN':'Deri Notes','FUT':'Futures','FXO':'COMM/FX DERI','FXMM':'FXMM SG','CLS':'FXMM SG','NOTES':'Notes'}

ref1_dict={'CMS':'Nostro','ELN':'Notes','IRS':'CRD/IRD','CS':'CRD/IRD','CE':'Bonds','EC':'Bonds','FLEX':'Equity Complex','BOND':'Bonds','REPO':'Bonds','EOC':'Bonds','CED':'Bonds','CPN':'Bonds','LDNSQ':'Controls','CD':'CVT',           'CVT':'Collateral','EQS':'Equity Complex','EST':'Equity Complex','EQUIT':'Equity Complex','EQD':'Equity Complex','DCE':'DCE','XSW':'FXMM SG','MATM':'FXMM SG','SMP':'COMM/FX DERI','SWAP':'COMM/FX DERI'}

vec_notes=vec_team & (np.array(df['Reference 4'].str.contains('ILN|ELN|NOTES',na=False))|np.array(df['Reference 1'].str.startswith(('ELN','NOTE'),na=False)))
vec_cvt=vec_team & (np.array(df['Reference 4'].str.contains('DVCO',na=False))|np.array(df['Reference 1'].str.startswith(('CVT','CD'),na=False)))
vec_eqdstr=vec_team & (np.array(df['Reference 4'].str.contains('EQS',na=False))|np.array(df['Reference 1'].str.startswith(('FLEX','EQD','EQUIT','EQS','EST'),na=False)))
vec_nos=vec_team & np.array(df['Reference 1'].str.startswith('CMS',na=False))
vec_ldn=vec_team & np.array(df['Reference 1'].str.startswith('LDNSQ',na=False))
vec_bonds=vec_team & (np.array(df['Reference 4'].str.contains('SS0',na=False))|(np.array(df['Reference 3'].str.contains(('MATURITY'),na=False))&np.array(df['L/S'].str.contains('SC',na=False)))|np.array(df['Reference 1'].str.startswith(('CE','EC','EOC','CPN','BOND','REPO','ECX','CED','ECU'),na=False)))
vec_irs=vec_team & np.array(df['Reference 1'].str.startswith(('IRS','CS'),na=False))
vec_comm=vec_team & np.array(df['Reference 1'].str.startswith(('SMP','SWAP'),na=False))
vec_fx=vec_team & np.array(df['Reference 1'].str.startswith(('XSW','MATM','NDF','MATF'),na=False))
vec_dce=vec_team & np.array(df['Reference 1'].str.startswith('DCE',na=False))
vec_ird=vec_team & np.array(df['Reference 1'].str.startswith(('IRS','CS','CF','OSWP'),na=False)) &np.array(df['strategy'].str.contains('I_|TRS|O_|STR SWAP|BD-SWPLINK|STR DEPOSIT',na=False))


df.loc[vec_notes,'Sub-Team']='Notes'
df.loc[vec_cvt,'Sub-Team']='Collateral'
df.loc[vec_eqdstr,'Sub-Team']='Equity Complex'
df.loc[vec_nos,'Sub-Team']='Nostro'
df.loc[vec_ldn,'Sub-Team']='London'
df.loc[vec_bonds,'Sub-Team']='Bonds'
df.loc[vec_comm,'Sub-Team']='COMM/FX DERI'
df.loc[vec_fx,'Sub-Team']='FXMM SG'
df.loc[vec_dce,'Sub-Team']='DCE'
df.loc[vec_ird,'Sub-Team']='IRD Complex'
df.loc[vec_irs,'Sub-Team']='CRD/IRD'

#Remove sub-team tagging for specific euroclear
vec_euroclear=np.array(df['SubAccount Description'].str.startswith('EUROCLEAR',na=False)) & np.array(~df['SubAccount'].str.startswith('68792416',na=False)) & np.array(df['Time Band'].str.startswith('1 Day',na=False))
vec_clearstream=np.array(df['SubAccount Description'].str.startswith('CLEARSTREAM',na=False)) & np.array(~df['SubAccount'].str.startswith('88652',na=False)) & np.array(df['Time Band'].str.startswith('1 Day',na=False))

df.loc[(df['Sub-Team'].str.contains('Bonds',na=False)) &(vec_euroclear|vec_clearstream),'Sub-Team']=''


########################################################################################################
#              Mapping Team from Sub-Team based on PGS                                                 #                                                             #
#                                                                                                      #  
########################################################################################################  

df['Team']=df['Sub-Team'].apply(lambda x:team_dict[x] if x in team_dict.keys() else '')


########################################################################################################
#             Cleaning df for output                                                                   #                                                             #
#                                                                                                      #  
######################################################################################################## 
#Create Aging col
df['Aging']=df['Time Band'].apply(lambda x:aging(x))
#Create Type col
df['Type']='Nostro'

#Rename match to proposed match and create user match col
df.rename(columns={'Match': 'Proposed Match'},inplace = True)
df['User Match']=0

df.drop(['component number'],axis=1,inplace=True)  

########################################################################################################
#             Add data validation                                                                      #                                                             #
#                                                                                                      #  
######################################################################################################## 

subteam_code=find_excel_pos(df,'Sub-Team')

#team_code=find_excel_pos(df,'Team')
cat_code=find_excel_pos(df,'Category')
stat_code=find_excel_pos(df,'Status')

last_row=df.shape[0]+1


subteam_crit='"Bonds,COMM/FX DERI,Collateral,CRD/IRD,DCE,DERI-EQD,Equity Complex,Finance,Futures,FXMM SG,FXMM RPC,IRD Complex,London,Notes,Nostro,Reconciliation,Unassigned"'
#team_crit='"Controls,CVT,DCE,Finance,Fixed Income,FXMM,Reconciliation,Structured,Unassigned"'  
cat_crit='"Acc Rule Config,Corp Action,CP Pymt Adj,Failed Trade,FIO Billing,Int/Fee/Charge,IPO,Nostro vs Clg Ac,Nostro/Funds,Pair Off/Netting,Rdg Diff/Setl Threshold,SBL Pdic Fee,Static Data,System Adj,Timing Diff,Wrong Biz Ent,Wrong Booking,Wrong MJE,Others"'
stat_crit='"No Clear Owner,Pending Adjustments,Pending Investigation,Pending Stakeholders,Pending Tech"'


########################################################################################################
#             Save to output file                                                                      #                                                             #
#                                                                                                      #  
######################################################################################################## 
outputfile=r'GL Breaks/Nostro/Output/Daily_Outstanding_Nostro_Singapore_'+prev_date()+'.xlsx'
df.to_excel(outputfile,index=False)
print('matching/tagging done')

########################################################################################################
#             Load excel to add data validation                                                        #                                                             #
#                                                                                                      #  
######################################################################################################## 
wb=load_workbook(filename=outputfile)

ws=wb.active

dv_subteam = DataValidation(type="list", formula1=subteam_crit, allow_blank=True)
#dv_team = DataValidation(type="list", formula1=team_crit, allow_blank=True)
dv_cat = DataValidation(type="list", formula1=cat_crit, allow_blank=True)
dv_stat = DataValidation(type="list", formula1=stat_crit, allow_blank=True)

dv_subteam.error ='Your entry is not in the list'
dv_subteam.errorTitle = 'Invalid Entry'

#dv_team.error ='Your entry is not in the list'
#dv_team.errorTitle = 'Invalid Entry'

dv_cat.error ='Your entry is not in the list'
dv_cat.errorTitle = 'Invalid Entry'

dv_stat.error ='Your entry is not in the list'
dv_stat.errorTitle = 'Invalid Entry'


ws.add_data_validation(dv_subteam)
#ws.add_data_validation(dv_team)
ws.add_data_validation(dv_cat)
ws.add_data_validation(dv_stat)

dv_subteam.add(subteam_code+str(2)+':'+subteam_code+str(last_row))
#dv_team.add(team_code+str(2)+':'+team_code+str(last_row))
dv_cat.add(cat_code+str(2)+':'+cat_code+str(last_row))
dv_stat.add(stat_code+str(2)+':'+stat_code+str(last_row))
    
########################################################################################################
#             Save output file                                                                         #                                                             #
#                                                                                                      #  
######################################################################################################## 

wb.save(outputfile)
print('Output file for '+prev_date()+' saved')


# In[ ]:





# In[ ]:





# In[ ]:




