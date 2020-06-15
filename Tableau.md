#!/usr/bin/env python
# coding: utf-8

#!/usr/bin/env python
# coding: utf-8

######################################################
## Author: Ben                                      ##
## Since:  2020-04-23                               ##    
## Copyright: Copyright 2020, TMO - DNA             ##
## Version: 0.1                                     ##
## Maintainer: Ben                                  ##
## Email:                                           ##
## Dashboard: GL breaks                             ##
## Status: UAT                                      ##
######################################################


# GL Dashboard Source Data Preparation 
# Compatible Python version - 3.7.4

### Main steps
# STEP 0: Check file and temp folder 
# (optional. avoid file being overwriteen while execution in progress)
# STEP 1: Read in the files in datafram
# STEP 2: Merge txn data/previous day
# STEP 3: Perform matching auto tagging
# STEP 4: write to Outfile
# STEP 5: 

### Import the necessary packages, modules and config file
import os, glob, re, sys
import pandas as pd 
pd.options.mode.chained_assignment = None
import pantab 
import numpy as np
from datetime import datetime, timedelta
from openpyxl import load_workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils.dataframe import dataframe_to_rows
import logging
import yaml as yaml
import shutil

from configparser import ConfigParser
from sqlalchemy import create_engine


### Configuration File
# Initialize ConfigParser
configur = ConfigParser()
# Read Config ini file
configur.read('env-configuration.ini')



### CREATION OF LOG FILE
# FORMAT = GL_Breaks_<YYYYMMDDHHMM>.log
now = datetime.now() # current date and time
date_time = now.strftime("%Y%m%d_%H%M%S")
print("Date and Time:",date_time)    
vloggerfile = "GL_breaks_" + date_time + ".log"
print("Logfile:",vloggerfile) 

# Setup logging configuration 
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger('GL_Breaks')
logger.setLevel(logging.DEBUG)

### CONFIGURE LOGGER
# FORMAT = GL_Breaks_<YYYYMMDDHHMM>.log
# Create file handler which logs even debug messages
log_file_path = configur.get('Log_File','Log_File_path')
fh = logging.FileHandler(log_file_path + vloggerfile)
fh.setLevel(logging.DEBUG)


# Create console handler with a higher log level
ch = logging.StreamHandler()
ch.setLevel(logging.ERROR)

# Create formatter and add it to the handlers
formatter = logging.Formatter('%(asctime)s - %(name)s - %(levelname)s - %(message)s')
ch.setFormatter(formatter)
fh.setFormatter(formatter)

# Add the handlers to logger
logger.addHandler(ch)
logger.addHandler(fh)


logger.info('Initialize Tableau data preparation script - ' + date_time)
logger.info('Finished importing libraries')



### Load for outstanding env-configuration.ini file paths 
## Raw data folder from GL_Breaks Access DB

raw_data_path = configur.get('Access_Raw_Input','Access_GL_Breaks_Rawdata_Folder')
drivex_raw_data_path= configur.get('Access_Raw_Input','DriveX_GL_Breaks_Rawdata_Folder')

## Archive data folder
archive_path = configur.get('Archive_Data', 'Archive_Data_Folder')  
drivex_archive_path = configur.get('Archive_Data', 'Drivex_Archive_Data_Folder')  

## Output file path
# Output file for processing
output_file_path = configur.get('Generate_Output', 'Output_Folder') 
drivex_output_file_path = configur.get('Generate_Output', 'DriveX_Output_Folder') 

# Note: This is in additon to write to MariaDB - GL_Breaks_primary Table
tableau_file_path = configur.get('Tableau_Input_Data', 'Tableau_Input_Pri_Data_folder') 
drivex_tableau_file_path = configur.get('Tableau_Input_Data', 'DriveX_Tableau_Input_Pri_Data_folder') 
# Note: This is in additon to write to MariaDB - GL_Breaks_agg Table
tableau_agg_file_path = configur.get('Tableau_Input_Data', 'Tableau_Input_Agg_Data_folder') 

## Reference data folder
# TDAP data - i.e. for product classification information
ref_tdap_path = configur.get('Reference_Data','TDAP_Data_Folder')  
drivex_ref_tdap_path = configur.get('Reference_Data','DriveX_TDAP_Data_Folder')  

#Mapping file for team from subteam
ref_team_path = configur.get('Reference_Data','Team_Data_Folder')  
drivex_ref_team_path = configur.get('Reference_Data','DriveX_Team_Data_Folder')  
#Mapping file for category from subcategory
ref_cat_path = configur.get('Reference_Data','Category_Data_Folder')  
drivex_ref_cat_path = configur.get('Reference_Data','DriveX_Category_Data_Folder')  
##Processed data folder
processed_file_path = configur.get('Process_Data','Processed_File_Folder')  
drivex_processed_file_path = configur.get('Process_Data','DriveX_Processed_File_Folder')  

logger.info('Completed read success - env-configuration.ini file ')



#STEP 0-1
########################################################################################################
#           Move working and reference file from DriveX to server                                      #
#                                                                                                      #  
########################################################################################################

nostrofile='*Nostro*' + '.xlsx'
bsfile='TMOps_BS3&Internal*'+'.xlsx'
masfile='MAS*' + '.xlsx'

filenum=len(glob.glob(drivex_processed_file_path+bsfile))+len(glob.glob(drivex_processed_file_path+nostrofile))+len(glob.glob(drivex_processed_file_path+masfile))

for i in glob.glob(drivex_processed_file_path+bsfile):
    source = i
    destination = processed_file_path    
    dest = shutil.move(os.path.join(source), os.path.join(destination,os.path.basename(source))  )
    
for i in glob.glob(drivex_processed_file_path+nostrofile):
    source = i
    destination = processed_file_path
    dest = shutil.move(os.path.join(source), os.path.join(destination,os.path.basename(source))  )

for i in glob.glob(drivex_processed_file_path+masfile):
    source = i
    destination = processed_file_path
    dest = shutil.move(os.path.join(source), os.path.join(destination,os.path.basename(source))  )    
    
    
logger.info(str(filenum)+' Working file in DriveX sync to server ')


catfile=r'Cat.xlsx'
pgsfile=r'PGS.xlsx' 
hyperfile=r'gl_breaks_data.hyper'

ref_filenum=len(glob.glob(drivex_ref_cat_path+catfile))+len(glob.glob(drivex_ref_team_path+pgsfile))+len(glob.glob(drivex_tableau_file_path+hyperfile))

for i in glob.glob(drivex_ref_cat_path+catfile):
    source = i
    destination = ref_cat_path    
    dest = shutil.move(os.path.join(source), os.path.join(destination,os.path.basename(source))  )

for i in glob.glob(drivex_ref_team_path+pgsfile):
    source = i
    destination = ref_team_path    
    dest = shutil.move(os.path.join(source), os.path.join(destination,os.path.basename(source))  )
    
for i in glob.glob(drivex_tableau_file_path+hyperfile):
    source = i
    destination = tableau_file_path   
    dest = shutil.move(os.path.join(source), os.path.join(destination,os.path.basename(source))  )

    
logger.info(str(ref_filenum)+' reference file in DriveX sync to server ')



#STEP 0-2
########################################################################################################
#           Move processed working file from 08 processed                                              #
#           to 99 archive                                                                              #  
########################################################################################################

def acc_ty(x):
    if x == 'Nostro':
        return 'Nostro'
    elif x == 'MAS':
        return 'MAS'
    return 'BS3'

hyperfile=tableau_agg_file_path+r'gl_breaks_data.hyper'
df = pantab.frame_from_hyper(hyperfile, table="data")  
tableuacol=list(df)
filelist = df[['Report_Date','Type']].drop_duplicates()
filelist['File']=filelist['Type'].apply (lambda x: acc_ty(x))
filelist['File'].drop_duplicates()
filelist['filename']=filelist['File']+'_'+(filelist['Report_Date']).dt.strftime("%y%m%d")



for f in glob.glob(processed_file_path+nostrofile):
    filestr='Nostro_'+(''.join(re.findall(r'[0-9]\d{5}', f)))
    if list(filelist['filename']).count(filestr) > 0: 
        source = f
        destination = archive_path
        dest = shutil.move(os.path.join(source), os.path.join(destination,os.path.basename(source))) 
        logger.info('File '+ f + ' moved to archive')                    
                           
for f in glob.glob(processed_file_path+bsfile):
    filestr='BS3_'+(datetime.strptime(''.join(re.findall(r'[0-9]\d{7}', f)),'%Y%m%d')).strftime('%y%m%d')
    if list(filelist['filename']).count(filestr) > 0:
        source = f
        destination = archive_path
        dest = shutil.move(os.path.join(source), os.path.join(destination,os.path.basename(source)))
        logger.info('File '+ f + ' moved to archive') 
        
for f in glob.glob(processed_file_path+masfile):    
    filestr='MAS_'+(datetime.strptime(''.join(re.findall(r'\d{2}\w{3}\d{4}', f)),'%d%b%Y')).strftime('%y%m%d')
    if list(filelist['filename']).count(filestr) > 0:
        source = f
        destination = archive_path
        dest = shutil.move(os.path.join(source), os.path.join(destination,os.path.basename(source)))
        logger.info('File '+ f + ' moved to archive')    



#STEP 1-1
########################################################################################################
#             Load mapping table PGS (for team)                                                        #
#             and Category (categorylv2)                                                               #
#             and master (list of cols)                                                                #   
######################################################################################################## 



#Create dictionary for team mapping
df_pgs=pd.read_excel(ref_team_path+pgsfile,na_values=[''],usecols="A:B")
dic_pgs={}

for i in df_pgs.values: 
    keys=i[1]
    dic_pgs[keys]=i[0]
dic_pgs['Untagged']='Untagged'

#Create dictionary for category mapping
df_cat=pd.read_excel(ref_cat_path+catfile,na_values=[''],usecols="A:B")
dic_cat={}

for i in df_cat.values: 
    keys=i[0]
    dic_cat[keys]=i[1]
dic_cat['Untagged']='Untagged'



logger.info('Mapping data loaded')



#STEP 1-2

########################################################################################################
#             Grab processed files Nosto/BS3                                                           #
#             from processed folder                                                                    #  
########################################################################################################

#Check if file exist
nostrofile='*Nostro*' + '.xlsx'
bsfile='TMOps_BS3&Internal*'+'.xlsx'

if len(glob.glob(processed_file_path+nostrofile)) == 0:

    logger.info('Nostro File not found')


if len(glob.glob(processed_file_path+bsfile)) == 0:

    logger.info('BS3 File not found')


if len(glob.glob(processed_file_path+nostrofile))+len(glob.glob(processed_file_path+bsfile))==0:
    logger.warning('No Nostro/BS3 file found')	
    sys.exit (0)
    
    
    
tempframe= []

for f in glob.glob(processed_file_path+nostrofile):
    df = pd.read_excel(f,skiprows=3,na_values=[''])
    if 'MATCH STATUS' in df: df['User Match']=df['MATCH STATUS'].astype(str) + df['User Match'].astype(str) 
    df['Resolved'] = np.where(df['User Match'].astype(str).str.contains('[A-Z]', na=False),1,0)
    df["Report_Date"] = datetime.strptime(re.findall(r'[0-9]\d{5}', f)[0],'%y%m%d')
    df[['Sub-Team', 'Category', 'Status']] = df[['Sub-Team','Category', 'Status']].fillna(value='Untagged')
    df['Categorylv2']=df['Category'].apply(lambda x:dic_cat[x] if x in dic_cat.keys() else '')
    df['Team']=df['Sub-Team'].apply(lambda x:dic_pgs[x] if x in dic_pgs.keys() else '')
    df[['Team','Categorylv2']] = df[['Team','Categorylv2']].fillna(value='Untagged')
    tempframe.append(df)

logger.info('Nostro data is generated')

for f in glob.glob(processed_file_path+bsfile):
    df = pd.read_excel(f,na_values=[''])
    df['Resolved'] = np.where(df['User Match'].astype(str).str.contains('[A-Z]', na=False),1,0)
    df["Report_Date"] = datetime.strptime(re.findall(r'[0-9]\d{7}', f)[0],'%Y%m%d')
    df[['Sub-Team', 'Category', 'Status']] = df[['Sub-Team','Category', 'Status']].fillna(value='Untagged')
    df['Categorylv2']=df['Category'].apply(lambda x:dic_cat[x] if x in dic_cat.keys() else '')
    df['Team']=df['Sub-Team'].apply(lambda x:dic_pgs[x] if x in dic_pgs.keys() else '')
    df[['Team','Categorylv2']] = df[['Team','Categorylv2']].fillna(value='Untagged')
    tempframe.append(df)

logger.info('BS3 data is generated')



#STEP 1-3

########################################################################################################
#             Grab processed files MAS                                                                 #
#             from processed folder                                                                    #  
########################################################################################################

def label_ls (df):    
    if df['LD'] > 0 :
        return 'LD'
    elif df['LC'] > 0:
        return 'LC'
    elif df['SC'] > 0:
        return 'SC'
    return 'SD'

def aging(x):
    try:
        if (x>0) & (x<6):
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
    
for f in glob.glob(processed_file_path+masfile):
    df_mas=pd.concat([pd.read_excel(x,skiprows=11,na_values=[''],sheet_names='MASTER') for x in glob.glob(processed_file_path+masfile)])
    Report_Date= datetime.strptime(''.join(re.findall(r'\d{2}\w{3}\d{4}', f)),'%d%b%Y')

    df1=df_mas.loc[(df_mas['Br'].isin([750]))]
    df1.columns.values[0] = 'Value Date'
    df1.columns.values[1] = 'Time Band'
    df1.columns.values[2] = 'Aging'
    df1.columns.values[3] = 'Business Entity'
    df1.columns.values[4] = 'Business Entity Description'
    df1.columns.values[5] = 'Reference 1'
    df1.columns.values[10] = 'Referece 4'
    df1.columns.values[11] = 'Remarks'


    df1['LD']= df1.iloc[:,6].fillna(0)
    df1['LC']= df1.iloc[:,7].fillna(0)
    df1['SC']= df1.iloc[:,8].fillna(0)
    df1['SD']= df1.iloc[:,9].fillna(0)

    df1.fillna('',inplace=True)
    df1=pd.concat([df1,pd.DataFrame(columns=list(tableuacol))],sort=True)
    df1.loc[:,'L/S']=df1.apply (lambda df1: label_ls(df1), axis=1)
    df1.loc[:,'Aging']=df1['Time Band'].apply(lambda x:aging(x))

    df1.loc[:,'Amount (Original Currency)']=df1['LD']+df1['LC']+df1['SC']+df1['SD']
    df1.loc[:,'Amount (SGD Equivalent)']=df1['Amount (Original Currency)']
    df1.loc[:,'Currency']='SGD'
    df1.loc[:,'Type']='MAS'
    df1.loc[:,'Entry Date']=df1['Value Date']
    df1.loc[:,'Report_Date']=Report_Date
    df1.loc[:,'New']='No'
    df1.loc[:,'Time Band']=df1['Time Band'].astype(str)+' Days'
    df1.loc[:,'Resolved'] = np.where(df1['Remarks'].astype(str).str.contains(r'\bmatch\b', na=False),1,0)
    df1.loc[:,'SGD Amount (Debit/Credit)'] = np.where(df1['L/S'].isin(['LD','SD']),df1['Amount (SGD Equivalent)']*-1,df1['Amount (SGD Equivalent)'])
    df1.loc[:,'Original CCY Amount (Debit/Credit)'] = df1['SGD Amount (Debit/Credit)']
    df1.loc[:,'Match'] = 0
    df1[['Sub-Team', 'Category', 'Status','Team','Categorylv2']] = df1[['Sub-Team','Category', 'Status','Team','Categorylv2']].fillna(value='Untagged')

    df1 = df1[df1.columns.intersection(tableuacol)]
    df1 = df1[tableuacol]
    tempframe.append(df1)


logger.info('MAS data is generated')



#STEP 1-4

########################################################################################################
#             Combine Nostro/BS3 and MAS                                                               #
#             dataframe to one                                                                         #  
########################################################################################################

df_tableau= pd.concat(tempframe, ignore_index=True,sort=True)
df_tableau=df_tableau[tableuacol]
df_tableau.fillna('',inplace=True)
df_tableau =df_tableau.drop(df_tableau[(df_tableau['Business Entity'].astype(str).str.contains('699') ) & (df_tableau['Remarks'].str.len() <1)].index)
df_tableau =df_tableau.drop(df_tableau[(df_tableau['Aging'].str.len() <1)].index)

#Generate daily feed file
for i in df_tableau['Report_Date'].unique():
    datestr=pd.to_datetime(i).strftime("%y%m%d")    
    df_daily = df_tableau[df_tableau['Report_Date']==i]
    dailyoutput=r'TableauFeed_'+datestr+'.xlsx'
    df_daily.to_excel(tableau_file_path+dailyoutput, index=False)
    logger.info('Tableau daily data for '+datestr+' is generated')




#STEP 1-5
########################################################################################################
#             Append new daily data to                                                                 #
#             master hyper file                                                                        #  
######################################################################################################## 


hyperfile=tableau_agg_file_path+r'gl_breaks_data.hyper'
df = pantab.frame_from_hyper(hyperfile, table="data")  
datalist = df['Report_Date'].unique()


df_tableau=df_tableau[~df_tableau['Report_Date'].isin(datalist)]

try:
    latestdata=df_tableau['Report_Date'].max().strftime("%y%m%d")
except ValueError:
    sys.exit('No new data to be updated')
    logger.info('No new data to be updated')

#Clean data types   
df_tableau["SGD Amount (Debit/Credit)"]=pd.to_numeric(df_tableau["SGD Amount (Debit/Credit)"],errors='coerce')    
df_tableau["Amount (Original Currency)"]=pd.to_numeric(df_tableau["Amount (Original Currency)"],errors='coerce')
df_tableau["Amount (SGD Equivalent)"]=pd.to_numeric(df_tableau["Amount (SGD Equivalent)"],errors='coerce')
df_tableau["Original CCY Amount (Debit/Credit)"]=pd.to_numeric(df_tableau["Original CCY Amount (Debit/Credit)"],errors='coerce')
df_tableau['Entry Date'] = pd.to_datetime(df_tableau['Entry Date'],errors='coerce')
df_tableau['Business Entity'] = df_tableau['Business Entity'].astype(str)
df_tableau['MX REF'] = df_tableau['MX REF'].astype(str).replace('\.0', '', regex=True)
df_tableau['Reference 1'] = df_tableau['Reference 1'].astype(str)
df_tableau['Reference 2'] = df_tableau['Reference 2'].astype(str)
df_tableau['Reference 3'] = df_tableau['Reference 3'].astype(str)
df_tableau['Resolved'] = df_tableau['Resolved'].astype('int64')
df_tableau['SubAccount'] = df_tableau['SubAccount'].astype(str)
df_tableau['Time Band'] = df_tableau['Time Band'].astype(str)
df_tableau['Value Date'] = pd.to_datetime(df_tableau['Value Date'],errors='coerce')
df_tableau['User Match'] = df_tableau['User Match'].astype(str)    
df_tableau['l4 product classification']=pd.to_numeric(df_tableau["l4 product classification"],errors='coerce')


#append to hyperfile
pantab.frame_to_hyper(df_tableau, hyperfile, table="data",table_mode="a")


logger.info('Tableau master hyper updated with '+latestdata+' daily feed')




#STEP 1-6
########################################################################################################
#             Prepare SQL conncetion                                                                   #
#                                                                                                      #  
######################################################################################################## 


configur = ConfigParser()
configur.read('env-configuration.ini')

vServer_CFG_file = configur.get('App_Server_Parameters','CFG_File')
vdb_db_config = configur.get('Database_Connectivity','db_config')

sys_configur = ConfigParser()
sys_configur.read(vServer_CFG_file)



vdb_server = sys_configur.get(vdb_db_config,'host')
vdb_port = sys_configur.get(vdb_db_config,'port')
vdb_user = sys_configur.get(vdb_db_config,'user')
vdb_password = sys_configur.get(vdb_db_config,'password')
vdb_database = sys_configur.get(vdb_db_config,'database')



print("reading app user configuration file successful!")

# create sqlalchemy engine
engine = create_engine("mysql+pymysql://{user}:{pw}@{server}:{port}/{db}"
                    .format(server=vdb_server,
                            port=int(vdb_port),
                            user=vdb_user,
                            pw=vdb_password,
                            db=vdb_database))




#STEP 1-7
########################################################################################################
#             Write df to SQL                                                                          #
#                                                                                                      #  
######################################################################################################## 
db_tab_cols = pd.read_sql('select * from GL_breaks_final_report limit 5', engine).columns.tolist()
df_tableau.reset_index(drop=True)
df_tableau.columns = db_tab_cols[1:]
df_tableau['Value_Date'] = pd.to_datetime(df_tableau['Value_Date'])

df_tableau.to_sql('gl_breaks_final_report', con=engine,if_exists='append',index= False)

logger.info('Daily feed for '+latestdata+' appended to sql')



#Step 1-8 Move working file from processed to archive
########################################################################################################
#              Move processed files to archive                                                         #
#                                                                                                      #  
########################################################################################################

for i in glob.glob(processed_file_path+bsfile):
    source = i
    destination = archive_path
    
    dest = shutil.move(os.path.join(source), os.path.join(destination,os.path.basename(source))  )

for i in glob.glob(processed_file_path+nostrofile):
    source = i
    destination = archive_path
    dest = shutil.move(os.path.join(source), os.path.join(destination,os.path.basename(source))  )
    
for i in glob.glob(processed_file_path+masfile):
    source = i
    destination = archive_path
    dest = shutil.move(os.path.join(source), os.path.join(destination,os.path.basename(source))  )    
    

logger.info('Working files archived')





