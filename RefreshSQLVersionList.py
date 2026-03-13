import pandas as pd
import pyodbc
from urllib.request import urlretrieve
import os
import subprocess
import urllib.request
from bs4 import BeautifulSoup


def display_message():
    Helpful_message = """SQL Code to run once the Python code has uploaded the new versions to the SQLServerVBuilds_New table

    -- Delete from the SQLServerBuilds_New table any records which already exist in
    -- SQLServerBuilds. (We only want to insert new records).
    DELETE [dbo].[SQLServerBuilds_New]
    WHERE ID IN (
    select new.id from [dbo].[SQLServerBuilds_New] new
    join dbo.SQLServerBuilds old
    on new.Build = old.Build
    )

    -- The remaining records in SQLServerBuilds_New must be new records, so stick them in
    insert into .SQLServerBuilds
    select [SQLServer], [Version], [Build], [FileVersion], [Description], [Link], [ReleaseDate],
           [SP], [CU], [SU], [HF], [RTM], [CTP], [New], [Withdrawn], [GDR]
    from [dbo].[SQLServerBuilds_New]
    """
    print(Helpful_message)

############## DOWNLOAD EXCEL FILE #######################
def download_excel_file():
    url = "https://aka.ms/sqlserverbuilds"
    filename = "SQLServerBuilds.xlsx"
    try:
        os.remove(filename)
    except OSError as e:
        ...

    urlretrieve(url, filename)

############## Get KB Description #######################
def get_kb_description(kb_url, ver_desc):
    # here we have to pass url and path
    # (where you want to save your text file)

    urllib.request.urlretrieve(kb_url,     # "https://support.microsoft.com/kb/956717",
                               "text_file.txt")
    file = open("text_file.txt", "r", errors="ignore")
    contents = file.read()

    soup = BeautifulSoup(contents, 'html.parser')

    kb_description = soup.find("title").get_text()
    file.close()

    kb_tidy_description = kb_description[:kb_description.find('- Microsoft Support')]
    kb_tidy_description = kb_tidy_description[:kb_description.find('- SQL Server | Microsoft Learn')]
    kb_tidy_description = kb_tidy_description.replace('Description of the security update','Security update')

    return kb_tidy_description

############## Set Flags #######################
def set_flags(servicing_model):

    ls_servicing_model = [
        {'Servicing Model': 'Cumulative Update','SP': 0,'CU': 1,'SU': 0,'HF': 0,'RTM': 0,'CTP': 0,'NEW': 0,'GDR': 0},
        {'Servicing Model': 'Service Pack','SP': 1,'CU': 0,'SU': 0,'HF': 0,'RTM': 0,'CTP': 0,'NEW': 0,'GDR': 0},
        {'Servicing Model': 'GDR','SP': 0,'CU': 0,'SU': 0,'HF': 0,'RTM': 0,'CTP': 0,'NEW': 0,'GDR': 1},
        {'Servicing Model': 'QFE Security Update','SP': 0,'CU': 0,'SU': 0,'HF': 1,'RTM': 0,'CTP': 0,'NEW': 0,'GDR': 0},
        {'Servicing Model': 'GDR for Azure Connect Pack','SP': 0,'CU': 0,'SU': 0,'HF': 0,'RTM': 0,'CTP': 0,'NEW': 0,'GDR': 1},
        {'Servicing Model': 'Cumulative Update with GDR','SP': 0,'CU': 1,'SU': 0,'HF': 0,'RTM': 0,'CTP': 0,'NEW': 0,'GDR': 1},
        {'Servicing Model': 'SP3 Azure Connect Feature Pack','SP': 1,'CU': 0,'SU': 0,'HF': 0,'RTM': 0,'CTP': 0,'NEW': 0,'GDR': 0},
        {'Servicing Model': 'Azure Connect Feature Pack','SP': 0,'CU': 0,'SU': 0,'HF': 0,'RTM': 0,'CTP': 0,'NEW': 0,'GDR': 0},
        {'Servicing Model': 'RTM','SP': 0,'CU': 0,'SU': 0,'HF': 0,'RTM': 1,'CTP': 0,'NEW': 0,'GDR': 0},
        {'Servicing Model': 'GDR for Service Pack','SP': 1,'CU': 0,'SU': 0,'HF': 0,'RTM': 0,'CTP': 0,'NEW': 0,'GDR': 1},
        {'Servicing Model': 'GDR Security Update','SP': 0,'CU': 0,'SU': 1,'HF': 0,'RTM': 0,'CTP': 0,'NEW': 0,'GDR': 1},
    ]

    dict_chosen_model = {'Servicing Model': 'Not Known','SP': 0,'CU': 0,'SU': 0,'HF': 0,'RTM': 0,'CTP': 0,'NEW': 0,'GDR': 0}

    for dict_smodel in ls_servicing_model:
        if dict_smodel['Servicing Model'] == servicing_model:
            dict_chosen_model = dict_smodel

    return dict_chosen_model

############## SQL Connect #######################
def sql_connect():
    server = 'sql-team.database.windows.net'  #'UKEDNDSK33\\SQL2022DEV'
    database = 'sql-team'  # 'MyTestDB'
    user = 'sqladmin'  # 'sqltest'
    password = str("{{bi)m{x7>[}") #str("Password1") #str("{{bi)m{x7>[}")
    connectionString = f'DRIVER={{SQL Server}};SERVER={server};DATABASE={database};UID={user};PWD={password}'
    #                    f'PWD="{password}"')
    print(connectionString)
    conn = pyodbc.connect(connectionString)
    return conn

#    server = 'sql-team.database.windows.net'
#    database = 'SQL-Team'
#    user = 'sqladmin'
#    password = '{bi)m{x7>['
#    connectionString = (f'DRIVER={MSOLEDBSQL19.1};SERVER={server};DATABASE={database};UID={user};'
#                        f'PWD="{password}"')
#    print(connectionString)
#    conn = pyodbc.connect(connectionString)
#    return conn

############## DOWNLOAD EXCEL FILE #######################
def sql_server_build_staging(builds_df, ver_desc, ver_num):
    conn = sql_connect()
    cursor = conn.cursor()

    sqlquery = """ INSERT SQLServerBuilds_New (SQLServer, Version, [Build], FileVersion, Description,
            Link, [ReleaseDate],SP, CU, SU, HF, RTM, CTP, NEW, GDR)
            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
    """
    for index, row in builds_df.iterrows():

         build = row["Build Number"]
         if ver_desc == "2008 R2":
            file_version = "2009.100." + build[6:]
         elif ver_desc == "2008":
             file_version = "2007.100." + build[6:]
         else:
             file_version = ver_desc + "." + ver_num + "0." + build[5:]
         link = row["KB URL"]
         if link.find('https://', link.find('https://') + 1) > 0:
             link = link[:link.find('https://', link.find('https://') + 1)]
         description = get_kb_description(link, ver_desc)
         release_date = str(row["Release Date"])[:10]
         servicing_model = row["Servicing Model"]
         dict_servicing_model_flags = set_flags(servicing_model)
         SP = dict_servicing_model_flags['SP']
         CU = dict_servicing_model_flags['CU']
         SU = dict_servicing_model_flags['SU']
         HF = dict_servicing_model_flags['HF']
         RTM = dict_servicing_model_flags['RTM']
         CTP = dict_servicing_model_flags['CTP']
         NEW = dict_servicing_model_flags['NEW']
         GDR = dict_servicing_model_flags['GDR']

         cursor.execute(sqlquery, str(ver_desc), str(ver_num), str(build), str(file_version),
                           str(description), str(link), str(release_date), bool(SP),bool(CU),bool(SU),bool(HF),bool(RTM),
                           bool(CTP),bool(NEW),bool(GDR))

    conn.commit()
    conn.close()


############## MAIN #######################
download_excel_file()

df = pd.read_excel('SQLServerBuilds.xlsx', sheet_name=None, nrows=10)

sqlVersions = [
 #   { 'ver_desc' : '2008', 'ver_num' : '10'} ,
 #   { 'ver_desc' : '2008 R2', 'ver_num' : '10.5'} ,
 #   { 'ver_desc' : '2012', 'ver_num' : '11'} ,
 #   { 'ver_desc' : '2014', 'ver_num' : '12'} ,
    { 'ver_desc' : '2016', 'ver_num' : '13'} ,
    { 'ver_desc' : '2017', 'ver_num' : '14'} ,
    { 'ver_desc' : '2019', 'ver_num' : '15'} ,
    { 'ver_desc' : '2022', 'ver_num' : '16'}
]


for sqlVer in sqlVersions:
    buildsDF = df[sqlVer["ver_desc"]]
    sql_server_build_staging(buildsDF, sqlVer["ver_desc"], sqlVer["ver_num"])

subprocess.call('cls', shell=True)

display_message()


