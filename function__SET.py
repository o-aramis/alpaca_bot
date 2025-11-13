import pandas as pd
import numpy as np
import os
import glob
import shutil
import time
import datetime as dt
from datetime import datetime
import openpyxl as op
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
import excel2img
from datetime import timedelta
from threading import Timer
import zipfile
#import matplotlib.pyplot as plt
import random


from variables import S_dir
from variables import AlpacaFilesMain_dir
from variables import ALRE_doc
from variables import INID_doc
from variables import ABOO_GO_doc
from variables import ABOO_doc
from variables import ChileTabPattern_doc
from variables import ChileTab_doc
from variables import ChileScreenshot_doc
from variables import CUP_REDA_dir
from variables import CUP_ABOO_dir
from variables import CUP_REPLAY_dir
from variables import COCO_dir
from variables import MOJO_dir
from variables import MOJO_doc
from variables import PARSE_MOJO_check_dir
from variables import CUP_INID_dir
from variables import MEM_dir
from variables import DATA_dir
from variables import MF_doc
from variables import TovarForCell
from variables import Alpaca_for_Belka
from variables import ABOO_OUT_doc
from variables import QCS_pattern_doc
from variables import AlpacaPhoto
from variables import QCS_doc
from variables import PLACING_doc
from variables import CUP_QCS_UPDATE_dir
from variables import DOCS_dir
from variables import STOP_parse_dir
from variables import CPL_doc
from variables import BDR_doc
from variables import BDR_To_Work_doc
from variables import POSTING_REP_doc
from variables import DB_Complaint_To_Work__1_doc
from variables import DB_Complaint_To_Work__2_doc
from variables import BD_COMPLAINT_doc
from variables import ComplaintToWork_pattern_doc
from variables import SQL_queries_dir
from variables import CUP_COMPLAINT_TO_WORK_dir
from variables import ManualRemoval_dir
from variables import Mis_mr_doc
from variables import C_Check_doc
from variables import CUP_ALPACA_ARCHIVE_dir
from variables import Plag_doc
from variables import CUP_UPDATING_DATABASE_dir
from variables import SS_DBR_REGISTRY_doc


#---ЗНАКОМСТВО (записываем подпись в документах)
def HELLO(user_id, message_text_list):
    try:
        user_id = str(user_id)
        message_text_list = list(message_text_list)
        UserMode_doc = MEM_dir + 'UserMode__' + user_id + '.txt'
        UserName_doc = MEM_dir + 'UserName__' + user_id + '.txt'
        UserPodpis_doc = MEM_dir + 'UserPodpis__' + user_id + '.txt'
        UserMode = open(UserMode_doc).read()

        
        if UserMode == 'жду имя':
            UserName = message_text_list[0]
            f = open(UserName_doc,'w')
            f.write(UserName)
            f.close

            otvet = [f'{UserName}, как подписывать твои данные?']


        elif UserMode == 'жду подпись':
            UserName = open(UserName_doc).read()
            UserPodpis = message_text_list[0]
            f = open(UserPodpis_doc,'w')
            f.write(UserPodpis)
            f.close

            otvet = [f'{UserName}, теперь твои данные будут подписаны так:\n\n{UserPodpis}\n\nЕсли хочешь изменить, напиши "забудь меня"']
            
        elif UserMode == '-':
            otvet = '-'

    
    except Exception as e:
        otvet = f'Ошибка функции HELLO: {e}'

    return otvet

def USER (user_id):
    try:
        id = str(user_id)
        UserName_doc = MEM_dir + 'UserName__' + id + '.txt'
        UserPodpis_doc = MEM_dir + 'UserPodpis__' + id + '.txt'

        if os.path.isfile(UserName_doc) == True:
            name = open(UserName_doc).read()
        else:
            name = 'хз Имя'

        if os.path.isfile(UserPodpis_doc) == True:
            podpis = open(UserPodpis_doc).read()
        else:
            podpis = 'хз Подпись'

        kartochka = [name, podpis]

    except Exception as e:
        kartochka = [f'ошибка имени: {e}', f'ошибка подписи: {e}']

    return kartochka

def MODE(user_id, message_text_list):
    try:
        user_id = str(user_id)
        message_text_list = list(message_text_list)
        UserMode_doc = MEM_dir + 'UserMode__' + user_id + '.txt'
        UserName_doc = MEM_dir + 'UserName__' + user_id + '.txt'
        UserPodpis_doc = MEM_dir + 'UserPodpis__' + user_id + '.txt'
        
        
        if os.path.isfile(UserMode_doc) == False:
            f = open(UserMode_doc,'w')
            f.write('жду имя')
            f.close

            print('создал UserMode жду имя')

            otvet = '-'

        UserMode = open(UserMode_doc).read()


        if os.path.isfile(UserName_doc) == False and os.path.isfile(UserPodpis_doc) == False:
            f = open(UserMode_doc,'w')
            f.write('жду имя')
            f.close

            otvet = '-'
            print(UserMode)

        elif os.path.isfile(UserName_doc) == True and os.path.isfile(UserPodpis_doc) == False:
            f = open(UserMode_doc,'w')
            f.write('жду подпись')
            f.close
            print(UserMode)

            otvet = '-'
        
        elif os.path.isfile(UserName_doc) == True and os.path.isfile(UserPodpis_doc) == True:
            f = open(UserMode_doc,'w')
            f.write('-')
            f.close
            print(UserMode)

            otvet = '-'
        

        
        if message_text_list[0] == 'забудь меня':
            if os.path.isfile(UserName_doc) == True:
                os.remove(UserName_doc)

            if os.path.isfile(UserPodpis_doc) == True:
                os.remove(UserPodpis_doc)

            
            f = open(UserMode_doc,'w')
            f.write('жду имя')
            f.close
            
            otvet = 'Я тебя забыл. Как тебя зовут?'


    except Exception as e:
        otvet = f'Ошибка функции MODE: {e}'

    return otvet

# Загружаем данные из СКК
def load_QCS():
    df = pd.read_csv(QCS_doc)
    df['№ ошибки'] = df['№ ошибки'].astype(str)
    df['Дата совершения ошибки'] = df['Дата совершения ошибки'].astype(str)
    df['Идентификатор объекта нарушения'] = df['Идентификатор объекта нарушения'].astype(str)
    df['Место операции'] = df['Место операции'].astype(str)
    df['login'] = df['login'].astype(str)
    df['concat'] = df['concat'].astype(str)
    return df

# Загружаем данные по ячейкам в DatapiFrame
def load_PLACING():
    df = pd.read_csv(PLACING_doc)
    df['moment'] = df['moment'].astype(str)
    df['scanit'] = df['scanit'].astype(str)
    df['item_id'] = df['item_id'].astype(str)
    df['cl'] = df['cl'].astype(str)
    df['cell'] = df['cell'].astype(str)
    return df

# Загружаем лист жалобы из ЖОЖ
def CPL_Complain():
    df = pd.read_excel(CPL_doc, sheet_name='Жалобы_DR_FF')
    return df

# Загружаем лист жалобы из ЖОЖ
def CPL_ApplicationForAppeal():
    df = pd.read_excel(CPL_doc, sheet_name='заявки на обжалование')
    return df

# Загружаем BDR
def BDR():
    df = pd.read_excel(BDR_doc, sheet_name='BDR_детализация_жалоб_ФФ_текущи')
    return df

# Загружаем BDR в работу
def BDR_TO_WORK():
    df = pd.read_excel(BDR_To_Work_doc, sheet_name='Жалобы_DR_FF')
    return df

# Загружаем ПОСТИНГ-отчёт
def POSTING_REP():
    df = pd.read_excel(POSTING_REP_doc, sheet_name='Выгрузка основной информации по')
    return df

# Загружаем StockTrackPlan пользователя
def STOCK_TRACK_PLAN_DF(user_id):
    user_id = str(user_id)
    df = pd.read_excel(DATA_dir + user_id + '__StockTrackPlan.xlsx', sheet_name='ST_Plan')
    return df

# таблица МЕГА КУБ по ключам
def MEGA_CUBE ():
    df = pd.read_excel(ALRE_doc, sheet_name='keys')
    for col in df.columns.tolist():
        df[col] = df[col].astype(str)
    return df

# таблица МЕГА КУБ по ключам
def TYPES_OF_MOV ():
    df = pd.read_excel(ALRE_doc, sheet_name='types_of_mov')
    cols = df.columns.tolist()
    df[cols[0]] = df[cols[0]].astype(str)
    df[cols[1]] = df[cols[1]].astype(str)
    return df

def MEGA_CUBE_GC (KeyCol):
    try:
        KeyCol = list(KeyCol)
        key = str(KeyCol[0])
        col = str(KeyCol[1])

        df = MEGA_CUBE ()
        val_pre = df.loc[df['key'] == key, col].values
        val = str(val_pre[0])


    except Exception as e:
        val = [f'Ошибка функции MEGA_CUBE_GC: {e}']

    return val

# Читаем Вожжи лист keys
def ALRE_SpaKeyList():
    df = pd.read_excel(ALRE_doc, sheet_name='keys')
    df['type'] = df['type'].astype(str)
    df['key'] = df['key'].astype(str)

    res = df.loc[df['type'] == 'spa', 'key'].values
    res = list(res)
    #Spalist_pre3 = Spalist_pre2[1:]
    return res

# Читаем Вожжи лист ENUMS
def ALRE_ENUMS():
    df = pd.read_excel(ALRE_doc, sheet_name='enums')
    df['cell_name_head'] = df['cell_name_head'].astype(str)
    df['zone'] = df['zone'].astype(str)

    return df

# список rep-ключей
def ALRE_RepKeyList():
    df = pd.read_excel(ALRE_doc, sheet_name='keys')
    df['type'] = df['type'].astype(str)
    #df['key'] = df['key'].astype(str)

    RepKey_list_df = df[df['type'] == 'rep']
    RepKey_list = RepKey_list_df['key'].to_list()
    #RepKey_list = list(RepKey_list)
    return RepKey_list

# Шапка ALLO
def ALLO_head():
    df = pd.read_excel(ALRE_doc, sheet_name='heads')
    column_names = df.columns.tolist()
    head_list = ['ALLO']
    for i in column_names[1:]:

        col_pre = df.loc[df['tab'] == 'ALLO', i].values
        col = col_pre[0]
        head_list.append(col)

    return head_list

# Шапка MF
def MF_head():
    df = pd.read_excel(ALRE_doc, sheet_name='heads')
    column_names = df.columns.tolist()
    head_list = ['MF']
    for i in column_names[1:]:

        col_pre = df.loc[df['tab'] == 'MF', i].values
        col = col_pre[0]
        head_list.append(col)

    return head_list

# Шапка INID
def INID_head():
    df = pd.read_excel(ALRE_doc, sheet_name='heads')
    column_names = df.columns.tolist()
    head_list = ['INID']
    for i in column_names[1:]:

        col_pre = df.loc[df['tab'] == 'INID', i].values
        col = col_pre[0]
        head_list.append(col)

    return head_list

# Шапка REDA
def REDA_head():
    df = pd.read_excel(ALRE_doc, sheet_name='heads')
    column_names = df.columns.tolist()
    head_list = ['REDA']
    for i in column_names[1:]:

        col_pre = df.loc[df['tab'] == 'REDA', i].values
        col = col_pre[0]
        head_list.append(col)

    return head_list

# Шапка ABOO
def ABOO_head():
    df = pd.read_excel(ALRE_doc, sheet_name='heads')
    column_names = df.columns.tolist()
    head_list = ['ABOO']
    for i in column_names[1:]:

        col_pre = df.loc[df['tab'] == 'ABOO', i].values
        col = col_pre[0]
        head_list.append(col)

    return head_list

# Шапка DT
def DT_head():
    df = pd.read_excel(ALRE_doc, sheet_name='heads')
    column_names = df.columns.tolist()
    head_list = ['DT']
    for i in column_names[1:]:

        col_pre = df.loc[df['tab'] == 'DT', i].values
        col = col_pre[0]
        head_list.append(col)

    return head_list

# определение типа ключа
def KEY_TYPE(key):
    key = str(key)
    df = MEGA_CUBE()
    tk_pre = df.loc[df['key'] == key, 'type'].values
    tk = str(tk_pre[0])
    return tk

# отткрываем и фильтруем MF
def AlpacaMF(MF_from_user):
    MF_from_user = str(MF_from_user)
    print('функция АЛЬПАКА-МФ')
    df = pd.read_excel(MF_from_user, sheet_name='ошибки')#, converters= {'дата и время совершения ошибки': pd.to_datetime})
    print(df)
    #df['ключ'] = df['ключ'].astype(int)
    df = df[(df['проверка'] != '-')]
    print('забираем только ок')
    print(df)
    df = df.fillna('-')
    print(df)
    
    # перебираем каждое значение времени и превращаем в строку
    dt_list_MF = df['дата и время совершения ошибки'].tolist()
    dt_list_str = []
    for dt_row in dt_list_MF:
        if isinstance(dt_row, datetime):
            dt_row_str = dt_row.strftime('%d.%m.%Y %H:%M:%S')
        else: dt_row_str = str(dt_row)
        
        dt_list_str.append(dt_row_str)
    
    # удаляем старый столбец
    del df['дата и время совершения ошибки']
    # вставляем новый
    df.insert(1, 'дата и время совершения ошибки', dt_list_str)
    
    # превращаем все столбцы в int, чтоб не было точки
    cols_list = df.columns.tolist()
    for col in cols_list[1:]:
            try:
                df[col] = df[col].astype(int)
                df[col] = df[col].astype(str)
            except:
                df[col] = df[col].astype(str)

            

    print(df)
    print(df.info())
    return df

def ABOO_GO_MisCol (MisCol):
    try:
        MisCol = list(MisCol)
        mis = str(MisCol[0])
        col = str(MisCol[1])

        df = pd.read_csv(ABOO_GO_doc)
        val_pre = df.loc[df['mis_id'] == mis, col].values
        val = str(val_pre[0])
        
    except Exception as e:
        val = f'Ошибка функции ABOO_GO_MisCol: {e}'

    return val

def PANDORA_BOX (MisCol):
    try:
        MisCol = list(MisCol)
        mis_id = str(MisCol[0])
        col_aboo = str(MisCol[1])

        # определяем сканит
        Scanit =  ABOO_GO_MisCol ([mis_id,'object_id'])

        # определяем сет атрибутов
        key = ABOO_GO_MisCol ([mis_id,'key'])

        
        ATval_1 = MEGA_CUBE_GC ([key, 'AT_1'])
        ATval_2 = MEGA_CUBE_GC ([key, 'AT_2'])
        ATval_3 = MEGA_CUBE_GC ([key, 'AT_3'])
        ATval_4 = MEGA_CUBE_GC ([key, 'AT_4'])
        ATval_5 = MEGA_CUBE_GC ([key, 'AT_5'])
        ATval_6 = MEGA_CUBE_GC ([key, 'AT_6'])
        ATval_7 = MEGA_CUBE_GC ([key, 'AT_7'])
        ATval_8 = MEGA_CUBE_GC ([key, 'AT_8'])
        ATval_9 = MEGA_CUBE_GC ([key, 'AT_9'])
        ATval_10 = ABOO_GO_MisCol ([mis_id,'primary_date_time_mis'])
        
        ColTARO_pre = MEGA_CUBE_GC ([key, col_aboo])
        ColTARO = ColTARO_pre[3:]

        ScanitATTsetCol = [Scanit,ATval_1,ATval_2,ATval_3,ATval_4,\
                           ATval_5,ATval_6,ATval_7,ATval_8,ATval_9,ATval_10,ColTARO]
        
        val = TARO(ScanitATTsetCol)
        

    except Exception as e:
        val = f'Ошибка функции PANDORA_BOX: {e}'

    return  val

def ChileTablo ():
    try:
        now = datetime.now()
        today = now.strftime('%Y-%m-%d')
        df = pd.read_csv(ABOO_doc)
        df = df[(df['date'] == today)]

        row_heads = [   '-', \
                        'нет файлов движений', \
                        'нет файла движений', \
                        'нет движения сканита', \
                        'дубль', \
                        'дубль по базе', \
                        'движение вне периода', \
                        'сверх лимита', \
                        'создана']
        df_res = pd.DataFrame({'1': row_heads})
        print(df_res)
        specy_pre = df['spec'].unique()
        specy = list(specy_pre)
        print(specy)
        kolvo_specov = len(specy)
        

        col_split = []
        for spec_i in specy:
            spec_i = str(spec_i)
            col = []
            
            for row_i in row_heads[1:]:
                row_i = str(row_i)
                df_i = df[(df['spec'] == spec_i) & (df['STATUS_mis'] == row_i)]
                val_i = len(df_i.index)
                #if val_i == 0:
                #    val_i = None
                col.append(val_i)
            
                col_fin = [spec_i] + col
            col_split.append(col_fin)

        for col_i in range (kolvo_specov):
            stolbec = list(col_split[col_i])
            df_res[str(specy[col_i])] = stolbec
        
        
        print(df_res)
        
        shutil.copy2(ChileTabPattern_doc, ChileTab_doc)
        wb = op.load_workbook(ChileTab_doc)
        ws = wb['data']

        for r in dataframe_to_rows (df_res, index=False, header=False):
                    ws.append(r)

        wb.save(ChileTab_doc)
        wb.close()
        
        excel2img.export_img(ChileTab_doc, ChileScreenshot_doc, 'tab', None)
        time.sleep(7)


        otvet = ['-','-']
        #return otvet


    except Exception as e:
        otvet = [f'Ошибка функции ChileTablo: {e}']

    return otvet

def COCO (file):
    try:
        file = str(file)
        slech = '/'
        tochka = '.'
        nom_slech = file.rfind(slech)
        nom_tochka = file.rfind(tochka)
        file_name = file[nom_slech + 1:nom_tochka]
        file_ras = file[nom_tochka:]

        now = datetime.now()
        moment = now.strftime('__%Y.%m.%d_%H%M%S')
        coco_file = COCO_dir + file_name + moment + file_ras

        if os.path.isdir(COCO_dir) == False:
            os.mkdir(COCO_dir)

        shutil.copy2(file, coco_file)
        
        otvet = '-'
        
    except Exception as e:
        otvet = f'Ошибка функции COCO: {e}'

    return otvet

def TAB_INID ():
    try:
        now = datetime.now()
        today = now.strftime('%Y-%m-%d')
        df = pd.read_csv(INID_doc)
        df = df[(df['date'] == today)]

        specy_pre = df['spec'].unique()
        specy = list(specy_pre)


        if len(df.index) == 0:
            otvet = 'за сегодня ошибок нет'
        
        else:
            stroki = []
            for i in specy:
                i = str(i)
                df_i = df[(df['spec'] == i)]
                kolvo_i = len(df_i.index)
                otvet_i = i + ' - ' + str(kolvo_i)
                stroki.append(otvet_i)

            otvet = stroki
        
            
        
    except Exception as e:
        otvet = f'Ошибка функции TAB_INID: {e}'

    return otvet

def ABOO_GO_DF ():
    try:
        INID_df = pd.read_csv(INID_doc)
        ABOO_df = pd.read_csv(ABOO_doc)
        mis_id_fin_list = ABOO_df['mis_id'].tolist()
        ABOO_GO_df = INID_df[~INID_df['mis_id'].isin(mis_id_fin_list) & INID_df['key']!=0]

        mis_kolvo = len(ABOO_GO_df.index)
        if mis_kolvo > 0:
            ABOO_GO_df.to_csv(ABOO_GO_doc, index=False)
            otvet = ['-','y']
        else:
            otvet = ['-','n']

    except Exception as e:
        otvet = f'Ошибка функции ABOO_GO_DF: {e}'

    return otvet

def RELA (df, ColInHead, ColInVal, ColOutHead):
    try:
        df = pd.DataFrame(df)
        val_pre = df.loc[df[ColInHead] == ColInVal, ColOutHead].values
        ColOutVal = val_pre[0]

    except Exception as e:
        ColOutVal = f'Ошибка функции RELA: {e}'

    return ColOutVal

def MOJO ():
    try:
        now = datetime.now()
        today = now.strftime('%Y.%m.%d')
        MOJO_today_dir = MOJO_dir + today + '/'
        
        if os.path.isdir(MOJO_today_dir) == False:
            os.mkdir(MOJO_today_dir)

        file_list_pre = os.listdir(MOJO_today_dir)

        if len(file_list_pre) == 0:
            MOJO_df = pd.DataFrame({'MOJO':[]})

        else:

            file_list = []
            for i in file_list_pre:
                i = str(i)
                file_i = MOJO_today_dir + i
                file_list.append(file_i)

            # создаем df
            df_list = []
            for f in file_list:
                f = str(f)
                df_i = pd.read_excel(f)
                df_list.append(df_i)
            
            MOJO_df = pd.concat(df_list)
        
            MOJO_df = MOJO_df.sort_values('Время движения', ascending=False)
        MOJO_df.to_csv(MOJO_doc, index=False)

        otvet = ['-','-']

    except Exception as e:
        otvet = f'ошибка функции MOJO: {e}'

    return otvet

def MOJO_DF ():
        
    now = datetime.now()
    today = now.strftime('%Y.%m.%d')
    MOJO_today_dir = MOJO_dir + today + '/'
    
    if os.path.isdir(MOJO_today_dir) == False:
        os.mkdir(MOJO_today_dir)

    file_list_pre = os.listdir(MOJO_today_dir)

    if len(file_list_pre) == 0:
        MOJO_df = pd.DataFrame({'MOJO':[]})

    else:

        file_list = []
        for i in file_list_pre:
            i = str(i)
            file_i = MOJO_today_dir + i
            file_list.append(file_i)

        # создаем df
        df_list = []
        for f in file_list:
            f = str(f)
            df_i = pd.read_excel(f)
            df_list.append(df_i)
        
        MOJO_df = pd.concat(df_list)
    
        MOJO_df = MOJO_df.sort_values('Время движения', ascending=False)
    #MOJO_df.to_csv(MOJO_doc, index=False)

    return MOJO_df

def INI_CODE (Inigma):
    try:
        Inigma = str(Inigma)
        IniKey = Inigma[0]
        indices = []
        index = -1
        
        while True:
            index = Inigma.find(IniKey, index + 1)
            if index == - 1:
                break
            indices.append(index)
        #print(indices)
        re_indices = list(reversed(indices))
        #print(re_indices)

        Code_list = []
        for i in re_indices:
            link_i = Inigma[i+1:]
            Inigma = Inigma[:i]
            Code_list.append(link_i)
        #print(Code_list)
        val = list(reversed(Code_list))

    except Exception as e:
        val = f'Ошибка функции INIGMA_to_list: {e}'

    return val

def TARO (df, ColInHead, ColInVal):
    try:
        df = pd.DataFrame(df)
        filtered_df = df[df[ColInHead] == ColInVal]
        filtered_df = pd.DataFrame(filtered_df)
        TARO_dic = filtered_df.to_dict('list')

    except Exception as e:
        TARO_dic = f'Ошибка функции TARO: {e}'

    return TARO_dic

def MOJO_TARO (ABGO_Taro, KEBO_Taro, MOJO_df):
    try:
        # определякм вводные данные
        ABGO_Taro = dict(ABGO_Taro)
        KEBO_Taro = dict(KEBO_Taro)
        MOJO_df = pd.DataFrame(MOJO_df)
        if len( MOJO_df) == 0:
             res = 'нет БД'
        else:
            # в дф-ке МОДЖО столбец с дато-временем превращаем из строки в дата-время
            MOJO_df['Время движения'] = pd.to_datetime(MOJO_df['Время движения'], format='%d.%m.%Y %H:%M:%S')

            print('определяем объект')
            object_id = str(ABGO_Taro['object_id'][0])
            print(object_id)
            

            # -----------------------------------------------------
            if KEBO_Taro['type'][0] == 'rep':
                res = 'ERROR: некорректный ключ ошибки'

            elif  len(MOJO_df) == 0:
                res = 'нет БД'

            else:
                check_MOJO_df = MOJO_df[MOJO_df['Экземпляр'] == object_id]

                if len(check_MOJO_df) == 0:
                    res = 'нет данных'

                else:
                    #########################################
                    print('определяем INIGMA_MOJO_TARO')
                    SuperInigma = KEBO_Taro['INIGMA_MOJO_TARO'][0]
                    print(SuperInigma)

                    #########################################
                    print('получаем лист Супер-иникодов')
                    SuperIniCode_list = INI_CODE (SuperInigma)
                    print(SuperIniCode_list)

                    # создаём словарь Инникодов: 1й ключ, 2й лист из суб-иникодов
                    FILTER_MOJO_List = []
                    for Ini in SuperIniCode_list:
                        Ini = str(Ini)
                        ########################
                        print('разбиваем на суб-иникоды')
                        SubIni = INI_CODE (Ini)
                        print(SubIni)
                        ########################
                        print('создаём элемент ФИЛЬТР МОДЖО ЛИСТА')
                        #######################################
                        print('1й суб-ини становится Колом')
                        Filter_ColVals = [SubIni[0]]
                        print(Filter_ColVals)

                        print('2й - листом Валом')
                        print('2й разбиваем Валы')
                        Filter_vals_list = INI_CODE (SubIni[1])
                        print(Filter_vals_list)
                        print('Собираем Filter_ColVals')
                        Filter_ColVals.append(Filter_vals_list)
                        print(Filter_ColVals)

                        print('добавляем в FILTER_MOJO_List')
                        FILTER_MOJO_List.append(Filter_ColVals)

                    ########################################
                    print('воооооооооооот полученный FILTER_MOJO_List')
                    print(FILTER_MOJO_List)
                    
                    
                    ###########################################
                    print('проверяем заказ на фильтрацию по времени')
                    # ---------------------------------------- 
                    if FILTER_MOJO_List[0][1] == ['-']:
                        TimeVal = datetime.strptime('31.12.2099 23:59:59', '%d.%m.%Y %H:%M:%S')
                    else: TimeVal = datetime.strptime(str(ABGO_Taro['primary_date_time_mis'][0]), '%d.%m.%Y %H:%M:%S')

                    ###########################################
                    print('первая итерация по времени и сканиту')
                    # ---------------------------------------- 
                    df = MOJO_df

                    df = df[(df[str(FILTER_MOJO_List[0][0])] <= TimeVal) & (df['Экземпляр'] == object_id)]
                    print(df)

                    df_list = []
                    for fil in range(len(FILTER_MOJO_List)-1):
                        ###########################################
                        print('промежуточная ДФ-ка')
                        # ---------------------------------------- 
                        df = df[df[str(FILTER_MOJO_List[fil+1][0])].isin(FILTER_MOJO_List[fil+1][1])]
                    
                        print(df)
                        df_list.append(df)

                    ###########################################
                    print('финальная ДФ-ка')
                    # ---------------------------------------- 
                    df_fin = pd.DataFrame(df_list[-1])
                    print(df_fin)
                    if len(df_fin) == 0:
                        res = 'нет движения'
                    else: res = df_fin.to_dict('list')

    except Exception as e:
        res = f'Ошибка функции MOJO_TARO: {e}'

    return res

def URL_MOJO_ii (ii_list):
    ii_list = list(ii_list)
    now = datetime.now()
    nazad = timedelta (180)
    vpered = timedelta (1)
    date_s_pre = now - nazad
    date_po_pre = now + vpered
    date_s = date_s_pre.strftime('%Y-%m-%d')
    date_po = date_po_pre.strftime('%Y-%m-%d')

    urls_MOJO_ii_list = []
    for x in ii_list:
        url_dt_ii = 'report_link_head' + date_s + 'report_link_body' + date_po + 'report_link_tail' + x
        urls_MOJO_ii_list.append(url_dt_ii)
    
    return urls_MOJO_ii_list

def DATETIME_TO_EXCEL (DateTimeIn):
    try:
        DateTimeIn = str(DateTimeIn)
        DateTime = datetime.strptime(DateTimeIn,'%Y-%m-%d %H:%M:%S')
        temp = dt.datetime(1899,12,30)
        delta = DateTime - temp
        res = float(delta.days) + (float(delta.seconds) / 86400)
        #res = str(res)
        #otvet = res.replace('.',',')
        otvet = res
    except Exception as e:
        otvet = f'Ошибка функции DATETIME_TO_EXCEL: {e}'

    return otvet

def RELOAD():
    if os.path.isdir(CUP_INID_dir) == True:
        shutil.rmtree(CUP_INID_dir)

    if os.path.isdir(CUP_REDA_dir) == True:
        shutil.rmtree(CUP_REDA_dir)

    if os.path.isdir(CUP_ABOO_dir) == True:
        shutil.rmtree(CUP_ABOO_dir)

    if os.path.isdir(CUP_REPLAY_dir) == True:
        shutil.rmtree(CUP_REPLAY_dir)

    if os.path.isdir(STOP_parse_dir) == True:
        shutil.rmtree(STOP_parse_dir)

    if os.path.isdir(CUP_COMPLAINT_TO_WORK_dir) == True:
        shutil.rmtree(CUP_COMPLAINT_TO_WORK_dir)

    if os.path.isdir(CUP_ALPACA_ARCHIVE_dir) == True:
        shutil.rmtree(CUP_ALPACA_ARCHIVE_dir)

    if os.path.isdir(CUP_UPDATING_DATABASE_dir) == True:
        shutil.rmtree(CUP_UPDATING_DATABASE_dir)



    if os.path.isdir(CUP_QCS_UPDATE_dir) == True:
        shutil.rmtree(CUP_QCS_UPDATE_dir)

def Repeater(interval, function):
    Timer(interval, Repeater, [interval, function]).start()
    function()

def STOCK_SCAN (scan, user_id):
    try:
        scan = str(scan)
        print(scan)
        user_id = str(user_id)
        # Загружаем данные из СКК
        SKK_df = load_QCS()
        SKK_iden_list = SKK_df['Идентификатор объекта нарушения'].tolist()
        mem_file = MEM_dir + user_id + '__ItemStockCheck.txt'
        if os.path.isfile(mem_file) == False:
            f = open(mem_file,'w')
            f.write('666')
            f.close

        # Загружаем данные из StockTrack
        ST_file = DATA_dir + user_id + '__StockTrack.csv'

        if scan[:2] == 'ii':
            if os.path.isfile(ST_file) == True:
                ST_df = pd.read_csv(ST_file)
                ST_Taro = TARO (ST_df, 'scanit', scan)
                if len(ST_Taro['item_id']) > 0:
                    otvet_ST = f'\n\ncn:   { ST_Taro['check_num'][0]}\nid:   {ST_Taro['item_id'][0]}\nsp:   {ST_Taro['supply'][0]}\ncl:   {ST_Taro['cell_full_name'][0]}\nsc:   {ST_Taro['sub_check'][0]}\n-------------------------------------\n{ST_Taro['name'][0]}'
                else: otvet_ST = ''
            else: otvet_ST = ''
        
            # есть в СКК?
            if scan in SKK_iden_list:
                otvet = 'дубль по СКК!'
            else:
                # нет в размещении?
                PLACING_df = load_PLACING()
                if scan not in PLACING_df['scanit'].tolist():
                    otvet = 'старьё!'
                else:
                    # если есть в размещении выясняем товар
                    item_id = RELA (PLACING_df, 'scanit', scan, 'item_id')
                    # этот товар нет в СКК?
                    if item_id not in SKK_iden_list:
                        cell = RELA (PLACING_df, 'scanit', scan, 'cell')
                        date = RELA (PLACING_df, 'scanit', scan, 'moment')
                        otvet = f"{cell}___{date}\nС В Е Ж А К !!!"
                    else:
                        # если есть в СКК записываем айдишку товара
                        f = open(mem_file,'w')
                        f.write(item_id)
                        f.close
        
                        otvet = 'за этот товар есть в СКК'
        

        if scan[:2] == 'cl':
            otvet_ST = ''
            PLACING_df = load_PLACING()
            SKK_df = load_QCS()
            cl_id = scan[2:]

            if cl_id not in PLACING_df['cl'].tolist():
                otvet = 'в этой ячейке нет свежего товара'
    
            else:
                print('ytttttttttttttttttttttttttttt')
                item_id = open(mem_file).read()
                cell_full_name_list = SKK_df[SKK_df['Идентификатор объекта нарушения'] == item_id]['Место операции'].to_list()
                cl_fn = RELA (PLACING_df, 'cl', cl_id, 'cell')
                if cl_fn in cell_full_name_list:
                    otvet = f"товар {item_id} ячейка {cl_fn}\nуже есть((("
                else:    
                    otvet = f"товар {item_id} ячейка {cl_fn}\nФ И К С И !!!"

    except Exception as e:
        otvet = f'ОШИБКА функции STOCK_SCAN: {e}'
        otvet_ST = ''

    return otvet + otvet_ST

def BELKA():
    try:
        df = pd.read_csv(INID_doc)
        s = INID_head()
        print(df)
        
        date = df[s[2]].tolist()
        scanit = df[s[8]].tolist()
        key = df[s[4]].tolist()
        komment = df[s[13]].tolist()
        photo = df[s[6]].tolist()
        spec = df[s[3]].tolist()

    
        BEL_df = pd.DataFrame({'дата': date,'сканит': scanit, 'ключ': key, 'комментарий': komment, 'фото': photo, 'контролёр': spec})
        BEL_df.to_excel(Alpaca_for_Belka, index= False)

        otvet = Alpaca_for_Belka


    except Exception as e:
        otvet = f'Ошибка функции BELKA: {e}'

    return otvet

def OUT_ABOO(par):
    try:
        par = str(par)
        now = datetime.now()
        today = now.strftime('%Y-%m-%d')
        df_pre = pd.read_csv(ABOO_doc)
        if par == 'today':
            df = df_pre[(df_pre['date'] == today)]
        elif par == 'full':
            df = df_pre

        print(df)
    
        df.to_excel(ABOO_OUT_doc, index= False)
        if len(df) == 0:
            otvet = '-'
        else: otvet = ABOO_OUT_doc

    except Exception as e:
        otvet = f'Ошибка функции OUT_ABOO: {e}'

    return otvet

def SKK(spec, par):
    try:
        spec = str(spec)
        par = str(par)

        now = datetime.now()
        today = now.strftime('%Y-%m-%d')
        df_pre = pd.read_csv(ABOO_doc)
        df_pre2 = df_pre[(df_pre['date'] == today) & (df_pre['STATUS_mis'] == 'к выставлению') & (df_pre['spec'] == spec)]
        
        # условие среза
        if par != 'full':
            mis_id_list = df_pre2['mis_id'].to_list()
            mis_id_crop = []
            for mis_id in mis_id_list:
                mis_id = str(mis_id)
                if mis_id[8:12] >= par:
                    mis_id_crop.append(mis_id)
            
            df_pre2 = df_pre2[df_pre2['mis_id'].isin(mis_id_crop)]
            


        mis_count = len(df_pre2)
        if mis_count == 0:
            otvet = [mis_count, '-']
        
        else:
            # создаём столбик с конвертированной датой
            DT_Col_list = df_pre2['SKK_MisDateTime'].tolist()
            DT_Conv_Col_list = []
            for dt in DT_Col_list:
                dt = str(dt)
                dt_conv_i = DATETIME_TO_EXCEL(dt)
                DT_Conv_Col_list.append(dt_conv_i)

            # cсобираем ДФку
            df = df_pre2.iloc [:, 15:-1]
            Sklad_col = df_pre2['SKK_Sklad'].tolist()
            df.insert(0, 'SKK_MisDateTime', DT_Conv_Col_list)
            df.insert(0, 'SKK_Sklad', Sklad_col)

            # создаём файл
            file_name = MEM_dir + 'СКК__' + spec + ' - ' + now.strftime('%Y%m%d_%H%M%S') + '.xlsx'
            shutil.copy2(QCS_pattern_doc, file_name)

            print(df)
            
            wb = op.load_workbook(file_name)
            ws = wb['Штрафы']

            for r in dataframe_to_rows (df, index=False, header=False):
                ws.append(r)

            wb.save(file_name)
            wb.close()
            otvet = [mis_count, file_name]
            print(otvet)


    except Exception as e:
        otvet = f'Ошибка функции SKK: {e}'

    return otvet

def LOD_JOURNAL():
    try:
        df = pd.read_csv(ABOO_doc)
        
        def FILTER_COLS (row):
            if row['SKK_Comment'][:14] == 'ООП Размещение':
                return 1
            else:
                return 0
            
        df['tar_filt'] = df.apply(FILTER_COLS, axis=1)
        df = df[df['tar_filt'] == 1]
        df = df[['date', 'object_id','photo','fio','STATUS_mis','spec']]
        df.columns = ['дата','scanit','фото','контролер','резолюция','спец КК']
        df['дата'] = pd.to_datetime(df['дата'])
        print(df.info())
        df['дата'] = df['дата'].apply(DATETIME_TO_EXCEL)
        
        now = datetime.now()
        otvet_doc = MEM_dir + 'Журнал ООП - ' + now.strftime('%Y%m%d__%H%M%S') + '.xlsx'
        df.to_excel(otvet_doc, index= False)

        wb = op.load_workbook(otvet_doc)
        ws = wb['Sheet1']

        # меняем формат столбца
        for row in range(10000):
            ws.cell(row + 1,1).number_format = 'DD.MM.YYYY'

        wb.save(otvet_doc)
        wb.close()

        otvet = ['Лови!', otvet_doc]

    except Exception as e:
        otvet = [f'Ошибка функции LOD_JOURNAL: {e}','-']

    return otvet

def KILL_REDA_ABOO ():
    if os.path.isdir(CUP_REDA_dir) == True:
        shutil.rmtree(CUP_REDA_dir)

    if os.path.isdir(CUP_ABOO_dir) == True:
        shutil.rmtree(CUP_ABOO_dir)

def QCS_UPDATE (file):
    try:
        if os.path.isdir(CUP_QCS_UPDATE_dir) == True:
            otvet = ['в данный момент база СКК уже обновляется']
        
        else:
            # создаём папку процесса
            os.mkdir(CUP_QCS_UPDATE_dir)
            # определяем скинутый файл
            file = str(file)
            file_full_name = DOCS_dir + file
            df_new_full_pre = pd.read_excel(file_full_name, sheet_name='Санкт_Петербург_')

            # открываем имеющуюся дата-сет и убираем из нового то, сто есть в старом
            if os.path.isfile(QCS_doc) == True:
                df_old = pd.read_csv(QCS_doc)
            else:
                df_old = pd.DataFrame({'№ ошибки': ['-'],
                                        'Дата совершения ошибки': ['-'],
                                        'Идентификатор объекта нарушения': ['-'],
                                        'Место операции': ['-'],
                                        'Логин нарушителя': ['-'],
                                        'СЦЕПКА__инд-р__место__логин': ['-']})


            MisID_old_list = df_old['№ ошибки'].tolist()
            df_new_pre = df_new_full_pre[~df_new_full_pre['№ ошибки'].isin(MisID_old_list)]


            if len(df_new_pre) == 0:
                otvet = ['текущая база СКК уже содершит эти данные']

            else:

                # собираем первые 4 столбца
                df = df_new_pre[['№ ошибки','Дата совершения ошибки', 'Идентификатор объекта нарушения','Место операции']]
                # делаем столбец с логинами из столбца с ФИО-логинами
                NameList = df_new_pre['Нарушитель'].tolist()
                LoginList = []
                for i in NameList:
                    i = str(i)
                    login_i = i[i.find('(') + 1:-1]
                    LoginList.append(login_i)
                    print(login_i)

                df.insert(4, 'Логин нарушителя', LoginList)
                print(df)
                # делаем столбец сцепки
                row_list = df['№ ошибки'].tolist()
                print(row_list)
                
                ConCat_list = []
                for row in row_list:
                    Id_r = RELA (df,'№ ошибки', row, 'Идентификатор объекта нарушения')
                    Pl_r = RELA (df,'№ ошибки', row, 'Место операции')
                    Lo_r = RELA (df,'№ ошибки', row, 'Логин нарушителя')
                    concat_r = str(Id_r) + str(Pl_r) + str(Lo_r)
                    ConCat_list.append(concat_r)
                    print(concat_r)

                df.insert(5, 'СЦЕПКА__инд-р__место__логин', ConCat_list)

                # объединяем новую и старую инфу
                df = pd.concat([df_old, df])


                if os.path.isfile(QCS_doc) == True:
                    os.remove(QCS_doc)

                if os.path.isfile(file_full_name) == True:
                    os.remove(file_full_name)
                

                df.to_csv(QCS_doc, index= False)
                print(df)

                otvet = ['база СКК обновлена']

        # удаляем папку процесса
        if os.path.isdir(CUP_QCS_UPDATE_dir) == True:
            shutil.rmtree(CUP_QCS_UPDATE_dir)

    except Exception as e:
        otvet = f'Ошибка функции QCS_UPDATE: {e}'
        # удаляем папку процесса
        if os.path.isdir(CUP_QCS_UPDATE_dir) == True:
            shutil.rmtree(CUP_QCS_UPDATE_dir)

    return otvet

def PHOTO (message_text_list):
    try:
        message_text_list = list(message_text_list)
        now = datetime.now()
    
        # определяем запрошенную дату
        if len(message_text_list) == 1:
            date = now.strftime('%Y.%m.%d')
        else:
            date = str(message_text_list[1])
            
        # определяем папку с фото запрошенной даты и названия файла-результата
        directory = AlpacaPhoto + 'AlpacaPhoto__' + date + '/'
        zip_file_name = MEM_dir + 'AlpacaPhoto__' + date

        # определяем ответы
        if os.path.isdir(directory) == False or len(os.listdir(directory)) == 0:
            otvet = [f'за дату {date} фоток нет','-']
        else:
            shutil.make_archive(zip_file_name, 'zip', directory)
            zip_file = zip_file_name + '.zip'
            otvet = ['лови!', zip_file]
    
    except Exception as e:
        otvet = [f'ОШИБКА функции PHOTO: {e}']

    return otvet

def ALPACA_ARCHIVE ():
    try:
        if os.path.isdir(CUP_ALPACA_ARCHIVE_dir) == True:
            otvet = ['Сейчас делаю такое, попробуй позже','-']
        else:
            now = datetime.now()
            date = now.strftime('%Y.%m.%d')

            # создаём папку процесса
            os.mkdir(CUP_ALPACA_ARCHIVE_dir)

            ################ ФОТО ###############################
            photo_today_dir = './AlpacaFiles/photos/AlpacaPhoto__' + date + '/'
            if os.path.isdir(photo_today_dir) == True:
                # проверяем наличие файлов
                photo_list = os.listdir(photo_today_dir)
                if len(photo_list) >0:
                    arch_photo_dir = CUP_ALPACA_ARCHIVE_dir + 'AlpacaPhoto__' + date + '/'
                    # создаём папку
                    os.mkdir(arch_photo_dir)
                    for photo in photo_list:
                        shutil.copy2(photo_today_dir + photo, arch_photo_dir + photo)
            print('фото готово')



            ################ АЛЬПАКА ###############################
            # определяем версию и создаём папку архива Альпаки
            all_file_list = os.listdir('./')
            AlpacaMainPyFileName = ''
            archive_name = ''
            for i in all_file_list:
                if os.path.isfile('./' + i) == True:
                    if i[:6] == 'Alpaca':
                        archive_name = archive_name + i[:-3]
                        AlpacaMainPyFileName = AlpacaMainPyFileName + i
                        print(AlpacaMainPyFileName)

            Alpaca_archive_dir = CUP_ALPACA_ARCHIVE_dir + archive_name + '/'
            os.mkdir(Alpaca_archive_dir)


            # копируем всё
            temp_zip_file_name = CUP_ALPACA_ARCHIVE_dir + 'temp_zip_file'
            shutil.make_archive(temp_zip_file_name, 'zip', './')
            temp_zip_file = temp_zip_file_name + '.zip'

            with zipfile.ZipFile(temp_zip_file, "r") as myzip:
                myzip.extractall(path=Alpaca_archive_dir)

            # сносим временный архив
            os.remove(temp_zip_file)

            
            # удаляем лишнее в корневой папке
            all_elements_list = os.listdir(Alpaca_archive_dir)
            target_folder_list = ['AlpacaFiles', 'AlpacaSettings']

            for i in all_elements_list:
                print(i)
                dir_i = Alpaca_archive_dir + i + '/'
                print(dir_i)
                file_i = Alpaca_archive_dir + i
                print(file_i)

                if os.path.isdir(dir_i) == True and i not in target_folder_list:
                    # удаляем
                    shutil.rmtree(dir_i)

                elif  os.path.isfile(file_i) == True:
                    if i == AlpacaMainPyFileName  or i =='variables.py' or i[:8] =='function':
                        pass
                    else:
                        os.remove(file_i)


            # удаляем лишнее в AlpacaFiles
            AlpacaFiles_dir = Alpaca_archive_dir + 'AlpacaFiles/'

            # удаляем папки, кооторые должны быть пусты, и создаём пустые папки с заглушками
            for name_empty_dir in ['__COCO', 'data', 'docs', 'photos']:
                empty_dir = AlpacaFiles_dir + name_empty_dir + '/'
                shutil.rmtree(empty_dir)
                os.mkdir(empty_dir)
                shutil.copy2(Plag_doc, empty_dir + 'Plag.txt')




            # СОЗДАЁМ АРХИВ
            otvet_doc_pre = MEM_dir + 'AlpacaArchive - ' + date
            shutil.make_archive(otvet_doc_pre, 'zip', CUP_ALPACA_ARCHIVE_dir)
            otvet_doc = otvet_doc_pre + '.zip'


            # сносим папку процесса
            shutil.rmtree(CUP_ALPACA_ARCHIVE_dir)
            
            otvet = ['лови!', otvet_doc]

    except Exception as e:
        otvet = [f'ОШИБКА функции ALPACA_ARCHIVE: {e}']

    return otvet

def COMMANDS_LIST(t):
    try:
        t = str(t)
        df = pd.read_excel(ALRE_doc, sheet_name='commands')
        df['input'] = df['input'].astype(str)
        if t == 'с':
            comm_type = 'command'
        elif t == 'к':
            comm_type = 'key'

        df = df[df['command_type'] == comm_type][['input', 'description']]
        input_list = df['input'].to_list()
        otvet = ''
        for i in input_list:
            i = str(i)
            desc = RELA(df, 'input', i, 'description')
            if comm_type == 'command':
                otvet = otvet + i + '\n' + desc + '\n' + '\n'
            elif comm_type == 'key':
                otvet = otvet + i + ' - ' + desc + '\n'

        
        
    except Exception as e:
        otvet = f'Ошибка функции COMMANDS_LIST: {e}'

    return otvet

def KEY_INFO():
    try:
        df = pd.read_excel(MF_doc, sheet_name='ключи')
        df['ключ'] = df['ключ'].astype(str)
        df = df.sort_values(by='ключ')
        print(df)
        key_list = df['ключ'].to_list()
        otvet = ''
        for k in key_list:
            k = str(k)
            desc = RELA(df, 'ключ', k, 'описание')
            otvet = otvet + k + ' - ' + desc + '\n'

    except Exception as e:
        otvet = f'Ошибка функции KEY_INFO: {e}'

    return otvet

def DATA_SET_STATUS():
    try:
        QCS_df = pd.read_csv(QCS_doc)
        Placing_df = pd.read_csv(PLACING_doc)
        CPL_Complain_df = CPL_Complain()
        CPL_Complain_df['date_ts'] = CPL_Complain_df['date_ts'].astype(str)
        CPL_Complain_df['Дата обработки'] = CPL_Complain_df['Дата обработки'].astype(str)
        CPL_Appeal_df = CPL_ApplicationForAppeal()
        CPL_Appeal_df['дата создания'] = CPL_Appeal_df['дата создания'].astype(str)
        BDR_df = BDR()



        otvet = 'СКК\n'
        if os.path.isfile(QCS_doc) == False:
            otvet = otvet + 'нет данных'
        else:
            otvet = otvet + f'кол-во строк: {len(QCS_df)}'

        otvet = otvet + '\n----------------------------------------\n'


        otvet = otvet + '\nРАЗМЕЩЕНИЕ\n'
        if os.path.isfile(PLACING_doc) == False:
            otvet = otvet + 'нет данных'
        else:
            otvet = otvet + f'кол-во строк: {len(Placing_df)}'
            otvet = otvet + f'\nпериод: {str(min(Placing_df['moment']))[:10]} - {str(max(Placing_df['moment']))[:10]}'
            # определяем уникальные этажи
            floors = Placing_df['cell'].str.slice(0,4)
            floors = floors.unique()
            otvet = otvet + '\nэтажи: '
            for f in floors:
                if list(floors)[-1] == f:
                    otvet = otvet + f'{f}'   
                else:
                    otvet = otvet + f'{f}, '
        otvet = otvet + '\n----------------------------------------\n'


        otvet = otvet + '\nЖУРНАЛ ОБРАБОТКИ ЖАЛОБ\n'
        if os.path.isfile(CPL_doc) == False:
            otvet = otvet + 'нет данных'
        else:
            otvet = otvet + f'кол-во строк: {len(CPL_Complain_df)}'
            otvet = otvet + f'\nпериод дат ТС: {str(min(CPL_Complain_df['date_ts']))} - {str(max(CPL_Complain_df['date_ts']))}'
            otvet = otvet + f'\nпериод обработки: {str(min(CPL_Complain_df['Дата обработки']))} - {str(max(CPL_Complain_df['Дата обработки']))}'
            df = CPL_Appeal_df[['номер заявки','дата создания', 'статус обработки']].dropna().tail()
            otvet = otvet + f'\nпоследняя заявка: {df['номер заявки'].tolist()[-1]} / {df['дата создания'].tolist()[-1]} / {df['статус обработки'].tolist()[-1]}'
        otvet = otvet + '\n----------------------------------------\n'

        otvet = otvet + '\nBDR\n'
        if os.path.isfile(BDR_doc) == False:
            otvet = otvet + 'нет данных'
        else:
            otvet = otvet + f'кол-во строк: {len(BDR_df)}'
            otvet = otvet + f'\nпериод дат ТС: {min(pd.to_datetime(BDR_df['date ts'])).strftime('%Y-%m-%d')} - {max(pd.to_datetime(BDR_df['date ts'])).strftime('%Y-%m-%d')}'
            otvet = otvet + f'\nдата обновления: {max(pd.to_datetime(BDR_df['date modify'])).strftime('%Y-%m-%d %H:%M')}'
        otvet = otvet + '\n----------------------------------------\n'


    except Exception as e:
        otvet = f'Ошибка функции DATA_SET_STATUS: {e}'

    return otvet

def GIVE_POSTING_LIST():
    try:
        if os.path.isfile(CPL_doc) == False:
            otvet = 'нет журнала'
        elif os.path.isfile(BDR_doc) == False:
            otvet = 'нет BDR'
        else:
            CPL_df = CPL_Complain()
            df_1 = CPL_df[['posting_number', 'item_id', 'Детализация ошибок', 'crm_source', 'ФИО контролера']]
            df_1['ФИО контролера'] = df_1['ФИО контролера'].astype(str)
            BDR_df = BDR()
            BDR_df = BDR_df[BDR_df['Статус обработки'] == 'не обработано']
            df_2 = BDR_df[['posting number', 'item id', 'Детализация ошибок', 'crm source']]
            df_2['ФИО контролера'] = [''] * len(df_2)
            df_2 = df_2.rename(columns={'posting number':'posting_number','item id':'item_id','crm source':'crm_source'})
            df = pd.concat([df_1, df_2], ignore_index=True)
            
            # определяем непролитые
            df['not_uploaded'] = df.duplicated(['posting_number', 'item_id', 'Детализация ошибок','crm_source'])
            # определяем дубли
            df['dupl'] = df.duplicated(['posting_number', 'item_id', 'Детализация ошибок'])
            # определяем признак разбора
            work_mark_list = []
            for i in range(len(df)):
                if df.loc[i, 'ФИО контролера'] != '' or df.loc[i, 'not_uploaded'] == True:
                    val_i = 'готово'
                
                elif df.loc[i, 'dupl'] == True:
                    val_i = 'дубль'
                else:
                    val_i = 'в работу'
                
                work_mark_list.append(val_i)
                print(val_i)

            df['work_mark'] = work_mark_list



            otvet = f'дубль: {work_mark_list.count('дубль')}\nв работу: {work_mark_list.count('в работу')}'


        
    except Exception as e:
        otvet = f'Ошибка функции GIVE_POSTING_LIST: {e}'

    return otvet

def POSTING_QUERY():
    try:
        df = BDR_TO_WORK()
        post_list = list(df['posting_number'].unique())
        query = ''
        for p in post_list:
            p = str(p)
            if post_list[-1] == p:
                query = query + p
            else:
                query = query + p + ', '

        now = datetime.now()
        doc_otvet = MEM_dir + 'posting_query - ' + now.strftime('%Y%m%d_%H%M%S') + '.txt'
        f = open(doc_otvet,'w')
        f.write(query)
        f.close
        
        otvet = ['Лови!', doc_otvet]
    except Exception as e:
        otvet = f'Ошибка функции POSTING_QUERY: {e}'

    return otvet

def DB_COMPLAINT_QUERY():
    try:
        df = POSTING_REP()
        ii_list = df['ШК экземпляра'].tolist()[:-1]
        query_body = str(ii_list)[1:-1]
        query_head = open(DB_Complaint_To_Work__1_doc).read()
        query_tail = open(DB_Complaint_To_Work__2_doc).read()
        query = query_head + query_body + query_tail

        now = datetime.now()
        doc_otvet = MEM_dir + 'DB_query - ' + now.strftime('%Y%m%d_%H%M%S') + '.txt'
        f = open(doc_otvet,'w')
        f.write(query)
        f.close

        otvet = ['Бобру привет передавай', doc_otvet]
    except Exception as e:
        otvet = f'Ошибка функции DB_COMPLAINT_QUERY: {e}'

    return otvet

def DB_STOCKTRACK_QUERY(user_id):
    try:
        user_id = str(user_id)
        df = STOCK_TRACK_PLAN_DF(user_id)

        p1 = open(SQL_queries_dir + 'DB_StockTrack/DB__StockTrack__1.txt').read()
        p2 = str(df['ItemID'].tolist())[1:-1]
        p3 = open(SQL_queries_dir + 'DB_StockTrack/DB__StockTrack__2.txt').read()
        p4 = str(df['поставка'].tolist())[1:-1]
        p5 = open(SQL_queries_dir + 'DB_StockTrack/DB__StockTrack__3.txt').read()
        query = p1 + p2 + p3 + p4 + p5

        now = datetime.now()
        doc_otvet = MEM_dir + 'DB_query_StockTrack - ' + now.strftime('%Y%m%d_%H%M%S') + '.txt'
        f = open(doc_otvet,'w')
        f.write(query)
        f.close

        otvet = ['Запрос для Бобра', doc_otvet]
    except Exception as e:
        otvet = f'Ошибка функции DB_STOCKTRACK_QUERY: {e}'

    return otvet

def CATEGORY_OF_COMPLAINT(return_mark, stock):
    try:
        return_mark = str(return_mark)
        stock = str(stock)
        
        if return_mark == 'нет' and stock not in ['0', '-']:
            res = 'A'
        elif return_mark == '-':
            res = 'B'
        elif return_mark in ['БО','WMS']:
            res = 'C'
        elif return_mark == 'нет' and stock in [0,'0', '-']:
            res = 'D'
        else: res = 'X'

    except Exception as e:
        res = f'Ошибка функции CATEGORY_OF_COMPLAINT: {e}'

    return res

def COMPLAINT_TO_WORK():
    try:
        if os.path.isdir(CUP_COMPLAINT_TO_WORK_dir) == True:
            otvet = ['такой запрос уже выполняется, жди','-']
        else:
            # создаём папку процеса
            os.mkdir(CUP_COMPLAINT_TO_WORK_dir )
            # отрываем список постинг-сканит
            POSTING_REP_df = POSTING_REP()
            PG_II_df = POSTING_REP_df[['Наименование постинга', 'ШК экземпляра']].iloc[:-1,]
            # оставляем только уникальные постинги
            PG_II_df = PG_II_df.drop_duplicates(subset='Наименование постинга', keep='first', inplace=False)
            print(PG_II_df)

            # открываем BDR в работу и меняем столбец даты
            BDR_TO_WORK_df = BDR_TO_WORK()
            BDR_TO_WORK_df['date_ts'] = pd.to_datetime(BDR_TO_WORK_df['date_ts'], format='%d.%m.%Y') + timedelta(hours = 23, minutes = 59)
            
            # открываем движения сканитов
            DB_df = pd.read_csv(BD_COMPLAINT_doc)
            # меняем формат столбца дата-времени
            DB_df['Время движения'] = pd.to_datetime(DB_df['Время движения'], format='%d.%m.%Y %H:%M:%S')
            # сортируем по времени и заменяем Nan
            DB_df = DB_df.sort_values(by='Время движения', ascending=False)
            DB_df['ID поставки'] = DB_df['ID поставки'].fillna('-')
            DB_df['Остаток'] = DB_df['Остаток'].fillna('-')

            # открываем типы жвижений и определяем их
            type_of_mov_df = TYPES_OF_MOV()
            BO_ret_mov = type_of_mov_df[type_of_mov_df['point'] == 'возврат БО']['MOJO'].tolist()
            WMS_ret_mov = type_of_mov_df[type_of_mov_df['point'] == 'возврат WMS']['MOJO'].tolist()

            # собираем необходимые столбцы
            return_list = []
            suplly_list = []
            cell_select_list = []
            ean_list = []
            stock_list = []
            ii_list = PG_II_df['ШК экземпляра'].tolist()
            for ii in ii_list:
                try:
                    ii = str(ii)
                    # ОПРЕДЕЛЯЕМ ВОЗВРАТ
                    # фильтруем движения наш сканит-дата ТС
                    date = RELA(BDR_TO_WORK_df, 'posting_number', RELA(PG_II_df, 'ШК экземпляра', ii, 'Наименование постинга'), 'date_ts')
                    print(ii)
                    print(date)
                    df = DB_df[(DB_df['Время движения'] <= date) & (DB_df['Экземпляр'] == ii)]
                    print(df)
                    # находим наш подбор
                    selects = df[df['Тип движения'] == 'Подбор']
                    select_index = min(list(selects.index))
                    # определяем всё кроме возврата
                    supply = df.loc[select_index, 'ID поставки']
                    cell_select = df.loc[select_index, 'Откуда']
                    ean = df.loc[select_index, 'EAN']
                    stock = df.loc[select_index, 'Остаток']
                    
                    # определяем возврат
                    # все движения до нашего подбора
                    movs_pre_sel = list(df.loc[select_index:, 'Тип движения'])
                    # перебираем и определяем возврат
                    for mov in movs_pre_sel:
                        mov = str(mov)
                        if mov in BO_ret_mov:
                            return_mark = 'БО'
                        elif mov in WMS_ret_mov:
                            return_mark = 'WMS'
                        elif len(movs_pre_sel) == 1:
                            return_mark = '-'
                        else: return_mark = 'нет'
                    

                except:
                    return_mark = supply = cell_select = ean = stock = '-'

                print(supply)
                print(cell_select)
                print(ean)
                print(stock)
                print(return_mark)

                suplly_list.append(supply)
                cell_select_list.append(cell_select)
                ean_list.append(ean)
                stock_list.append(stock)
                return_list.append(return_mark)

            # собираем таблицу доп инфы
            INFO_df = PG_II_df.rename(columns={'Наименование постинга': 'posting_number', 'ШК экземпляра': 'ScanIT'})
            print(INFO_df)
            INFO_df['возврат'] = return_list
            print(INFO_df)
            INFO_df['поставка'] = suplly_list
            print(INFO_df)
            INFO_df['ячейка подбора'] = cell_select_list
            print(INFO_df)
            INFO_df['EAN'] = ean_list
            print(INFO_df)
            INFO_df['сток'] = stock_list
            # добавляем столбец категория жалобы

            # готовим 1ю половину таблицы - добавляем пустые столбцы в DBR в работу
            for null_cell in range (9):
                BDR_TO_WORK_df[str(null_cell + 1)] = [None] * len(BDR_TO_WORK_df)

            # женим таблицы
            res_df = BDR_TO_WORK_df.merge(INFO_df, on='posting_number')
            res_df['date_ts'] = res_df['date_ts'] - timedelta(hours = 23, minutes = 59)
            res_df['date_ts'] = res_df['date_ts'].apply(DATETIME_TO_EXCEL)
            res_df['категория жалобы'] = res_df.apply(lambda row: CATEGORY_OF_COMPLAINT(row['возврат'], row['сток']), axis=1)     

            print(BDR_TO_WORK_df)
            print(INFO_df)
            print(res_df)

            # копируем шаблон, называем заполняем
            now = datetime.now()
            otvet_doc = MEM_dir + 'Жалобы в работу - ' + now.strftime('%Y.%m.%d') + '.xlsx'
            shutil.copy2(ComplaintToWork_pattern_doc, otvet_doc)
            

            wb = op.load_workbook(otvet_doc)
            ws = wb['жалобы']
            ws2 = wb['свод']

            for r in dataframe_to_rows (res_df, index=False, header=False):
                ws.append(r)

            # меняем формат столбца
            for row in range(3000):
                ws.cell(row + 1,1).number_format = 'DD.MM.YYYY'

            wb.save(otvet_doc)
            wb.close()

            
            if os.path.isdir(CUP_COMPLAINT_TO_WORK_dir) == True:
                shutil.rmtree(CUP_COMPLAINT_TO_WORK_dir)
            otvet = ['Лови!', otvet_doc]
        
    except Exception as e:
        otvet = f'Ошибка функции COMPLAINT_TO_WORK: {e}'

    return otvet

def STOCK_TRACK_SET(user_id, db_query):
    try:
        print('начали')
        user_id = str(user_id)
        db_query = str(db_query)
        DB_df = pd.read_csv(db_query)
        plan_df = STOCK_TRACK_PLAN_DF(user_id)
        enums_df = ALRE_ENUMS()
        
        # ф-ця для создания списка доп столбцов к выгрузке

        def st_tail (row):
            vals_list = []
            row_filt_df = plan_df[(plan_df['ItemID'] == row['item_id']) & (plan_df['поставка'] == row['supply'])]
            row_filt_df = pd.DataFrame(row_filt_df)
            #print(row_filt_df)
            
            try:
                check_num = row_filt_df['чек-номер'].to_list()[0]
            except:
                check_num = 'Alpaca_sub_error'
            vals_list.append(check_num)

            try:
                target_cell_name = row_filt_df['целевая ячейка'].to_list()[0]
            except:
                target_cell_name = 'Alpaca_sub_error'
            vals_list.append(target_cell_name)

            try:
                sub_check = row_filt_df['предмет проверки'].to_list()[0]
            except:
                sub_check = 'Alpaca_sub_error'
            vals_list.append(sub_check)

                
            # получим все части адреса ячейки
            try:
                cell_full_name = str(row['cell_full_name'])
                print(cell_full_name)
                cell_sub_list = INI_CODE ('-' +  cell_full_name)
                for i in cell_sub_list:
                    vals_list.append(i)
            except:
                vals_list + ['sub_sub_error'] * 4

            return vals_list

        print('дошли до запуска')
        res_list = DB_df.apply(st_tail, axis=1).to_list()
        print(res_list)

        # дополним таблицу
        heads_list = ['check_num', 'target_cell', 'sub_check', 'zone', 'row_in_stock', 'rack','cell']
        for i in range(len(heads_list)):
            # соберём столбик
            col_i = []
            for r in res_list:
                if heads_list[i] == 'zone':
                    try:
                        val = enums_df[enums_df['cell_name_head'] == str(r[i])]['zone'].to_list()[0]
                        print(val)
                    except:
                        val = str(r[i])

                
                else: val = r[i]
                col_i.append(val)

            DB_df[heads_list[i]] = col_i

        df = DB_df
        # меняем формат столбцов ряд и шкаф на числовой
        df['row_in_stock'] = pd.to_numeric(df['row_in_stock'], errors='coerce')
        df['rack'] = pd.to_numeric(df['rack'], errors='coerce')
        
        # сортируем по адресам
        df = df.sort_values(['zone', 'row_in_stock', 'rack','cell'])
        # укажем некоторые типы
        df['item_id'] = df['item_id'].astype(int)
        df['supply'] = df['supply'].astype(int)
        df['ean'] = df['ean'].astype(str)

        # Удаляем предыдущий сток трек для пользователя
        set_file = DATA_dir + user_id + '__StockTrack.csv'
        if os.path.isfile(set_file) == True:
            os.remove(set_file)

        df.to_csv(set_file, index= False)


        otvet = 'Твой StockTrack создан'
    except Exception as e:
        otvet = f'Ошибка функции STOCK_TRACK_SET: {e}'

    return otvet

def MANUAL_REMOVAL_LIST(mis_list):
    try:
        if os.path.isdir(ManualRemoval_dir) == True:
            otvet = 'выполняется предыдущий запрос, попробуй позже'

        else:
            os.mkdir(ManualRemoval_dir)
            print('папку создал')
            mis_list = list(mis_list)
            print(mis_list)
            df = pd.DataFrame({'mis_id': mis_list})
            print(df)
            df.to_csv(Mis_mr_doc, index= False)
            
            otvet = f'запрос на удаление ошибок в кол-ве {len(mis_list)} шт принят'
    except Exception as e:
        otvet = f'Ошибка функции MANUAL_REMOVAL_LIST: {e}'

    return otvet

def DELAY_OF_PLACING (Taro):
    try:
        Taro = dict(Taro)
        fix_date_str = str(Taro['date'][0])
        mis_date_str = str(Taro['SKK_MisDateTime'][0])

        if (datetime.strptime(fix_date_str,'%Y-%m-%d') - datetime.strptime(mis_date_str[:10],'%Y-%m-%d')).days > 14:
            return True
        else: return False

    except Exception as e:
        return f'Ошибка функции PLACING: {e}'

def C_CHECK_NOTE(note):
    f = open(C_Check_doc,'w')
    f.write(note)
    f.close

def KILL_MF():
    try:
        if  os.path.isfile(ABOO_GO_doc) == False:
            otvet = 'Нечего убивать, такой процес сейчас не идёт'
        else:
            ABOO_GO_df = pd.read_csv(ABOO_GO_doc)
            mis_id_list = ABOO_GO_df['mis_id'].tolist()

            INID_df = pd.read_csv(INID_doc)
            INID_df = INID_df[~INID_df['mis_id'].isin(mis_id_list)]

            INID_df.to_csv(INID_doc, index= False)

            otvet = 'Битые логи удалила, перезапускай меня'

    except Exception as e:
        otvet = f'Ошибка функции KILL_MF: {e}'

    return otvet

def LOD_DAILY_REPORT (message_text_list):
    try:
        message_text_list = list(message_text_list)
        now = datetime.now()
    
        # определяем запрошенную дату
        if len(message_text_list) == 1:
            date = now.strftime('%Y-%m-%d')
        else:
            date = str(message_text_list[1]).replace('.','-')


        # получаем данные с АБУУ
        ABOO_df = pd.read_csv(ABOO_doc)
        ABOO_df = ABOO_df[ABOO_df['date'] == date]
        
        if len(ABOO_df) == 0:
            otvet = [f'За дату {date} данных в книге нет или неправильно написана дата (надо так: ГГГГ.ММ.ДД)','-']
        else:
            # собираем ответные файлы
            otvet_doc = []
            # делаем столбец с меткой для фильтрации
            def filter_def (row):
                if row['SKK_Comment'][:14] == 'ООП Размещение' and row['STATUS_mis'] == 'к выставлению':
                    return 'к выставлению'
                elif row['SKK_Comment'][:14] == 'ООП Размещение' and row['STATUS_mis'] != 'к выставлению':
                    return 'некорректная'
                else: return '-'
            
            ABOO_df['fil'] = ABOO_df.apply(filter_def, axis=1)
            ABOO_df = ABOO_df[ABOO_df['fil'] != '-']
            if len(ABOO_df) == 0:
                otvet = [f'За дату {date} строк с префиксом ООП Размещение нет','-']
            else:
                df = ABOO_df[['date', 'object_id', 'photo', 'fio', 'STATUS_mis', 'spec']]
                controlers_list = df['fio'].unique().tolist()
                for con in controlers_list:
                    df_all = df[df['fio']== con]
                    mis_num = len(df_all)
                    df_ok = df_all[df_all['STATUS_mis'] == 'к выставлению']
                    mis_ok_num = len(df_ok)
                    mis_bad_num = mis_num - mis_ok_num

                    labels = ['некорректные','к выставлению']
                    values = [mis_bad_num,mis_ok_num]
                    explode = [0.2,0]
                    #plt.figure()
                    #plt.title(f'ООП Контроль размещения {date}\n{con} - конверсия {int(mis_ok_num/mis_num*100)}%')
                    #plt.pie(values,labels=labels,explode=explode,shadow=True,autopct='%1.0f%%',startangle=45)
                    #plt.axis('equal')
                    chart_doc = MEM_dir + 'LOD_chart - ' + date + '__' + str(random.randint(0, 999)) + '.png'
                    #plt.savefig(chart_doc)
                    otvet_doc.append(chart_doc)

                # сохраняем таблицу
                df.columns = ['дата','scanit','фото','контролер','резолюция','спец КК']
                tab_file = MEM_dir + 'ООП проверка контроля размещения - ' + date + '.xlsx'
                df.to_excel(tab_file, index= False)
                otvet_doc.append(tab_file)

                otvet = ['Лови! Я опять всё за тебя сделала, какая же я молодец!', otvet_doc]
    
    except Exception as e:
        otvet = [f'ОШИБКА функции LOD_DAILY_REPORT: {e}']

    return otvet

def DOC_MARK(doc):
    try:
        # если документ с метной
        try:
            df = pd.read_excel(doc,sheet_name='alpaca_mark')
            otvet = df.columns.tolist()[0]
            print(otvet)

        # если без метки
        except:
            # проверка на СКК
            try:
                df = pd.read_excel(doc,sheet_name='Санкт_Петербург_')
                otvet = 'QCS'
            except: otvet = '-'

    except Exception as e:
        otvet = f'Ошибка функции DOC_MARK: {e}'

    return otvet

def UPDATING_DATABASE (mark, doc_full):
    try:
        if os.path.isdir(CUP_UPDATING_DATABASE_dir) == True:
            otvet = 'в данный момент база уже обновляется'
        
        else:
            # создаём папку процесса
            os.mkdir(CUP_UPDATING_DATABASE_dir)
            # определяем скинутый файл
            doc_full = str(doc_full)
            
            # СКК
            if mark == 'QCS':
                df = pd.read_excel(doc_full, sheet_name='Санкт_Петербург_')
                print(df.head())
                print(df.info())

                # делаем всё текстом
                cols = df.columns.tolist()
                for col in cols:
                    df[col] = df[col].astype(str)
                print(df.info())

                # нормализуем дату фиксации
                def norm_date (row):
                    return row['Дата фиксации ошибки'][:10]
                df['Дата фиксации ошибки'] = df.apply(norm_date, axis=1)
                df['Дата фиксации ошибки'] = pd.to_datetime(df['Дата фиксации ошибки'],format='%d.%m.%Y')

                # добавляем столбец с логином
                def login_col (row):
                    i = row['Нарушитель']
                    return i[i.find('(') + 1:-1]
                df['login'] = df.apply(login_col, axis=1)
                print(df.head())
                print(df.info())

                # добавляем столбец сцепки
                def concat(row):
                    return row['Идентификатор объекта нарушения'] + row['Место операции'] + row['login']
                df['concat'] = df.apply(concat, axis=1)
                print(df.head())
                print(df.info())
                
                # удаляем старую базу, если есть
                if os.path.isfile(QCS_doc) == True:
                    os.remove(QCS_doc)

                # сохраняем датасет
                df.to_csv(QCS_doc, index= False)
                print(df)

                # характеристики
                col_vals = df['Метод начисления ошибки'].unique().tolist()
                if len(col_vals) == 1:
                    methods = col_vals[0]
                else:
                    methods = ''
                    for i in col_vals:
                        if col_vals.index(i) == 0:
                            methods = methods + i
                        else:
                            methods = methods + ', ' + i
                

                otvet = f'''база СКК обновлена:\nстроки: {len(df)}\nдаты: {df['Дата фиксации ошибки'].min().strftime('%d.%m.%Y')} - {df['Дата фиксации ошибки'].max().strftime('%d.%m.%Y')}\nметоды: {methods}'''

            elif mark == 'tablo':
                now = datetime.now()
                df_bdr = pd.read_excel(doc_full, sheet_name='реестр SS BDR')

                # создаём таблицу текущего месяца
                df_bdr = df_bdr[df_bdr['дата'].dt.strftime('%m.%Y') == now.strftime('%m.%Y')]
                df_bdr['постинги'] = df_bdr['постинги'].fillna(0)
                print(df_bdr)
                df_bdr['постинги'] = pd.to_numeric(df_bdr['постинги'], downcast='integer')
                print(df_bdr)
                release_list = df_bdr['постинги'].tolist()

                
                for i in range(len(release_list)):
                    print(i)
                    # заменяем 0 на заглушку
                    if release_list[i-1] == 0:
                        release_list[i-1] = '-'

                print(release_list)
                # создаём столбец с выходом в день
                #def forecast_release(row):
                #    per_day_list = []
                #    if row['постинги'] != '-':
                #        return row['постинги']
                #    else:
                forecast_per_day_list = []
                for r in range(len(release_list)):
                    print(r)
                    val = release_list[i]
                    print(val)
                    if val != '-':
                        forecast_per_day_list.append(val)
                        print(val)
                    else:
                        if r in [0,1,2]:
                            forecast_per_day_list.append(300000)
                        else:
                            s = int(sum(release_list[:r]))
                            print(s)
                            d = int(r-1)
                            print(d)
                            res = int(s/d)
                            print(res)
                            forecast_per_day_list.append(res)
                
                df_bdr['forecast_per_day'] = forecast_per_day_list

                print(release_list)
                print(df_bdr)
                print(df_bdr.info())

                

                # удаляем старую базу, если есть
                #if os.path.isfile(SS_DBR_REGISTRY_doc) == True:
                #    os.remove(SS_DBR_REGISTRY_doc)
                
                otvet = 'смотриммммммммммммммммммммммм'

                

            else: otvet = 'Я потеряла метку в файле, ничего не понимаю...'
        #--------------------------------------------------------------------------

        # удаляем присланный файл
        if os.path.isfile(doc_full) == True:
            os.remove(doc_full)

        # удаляем папку процесса
        if os.path.isdir(CUP_UPDATING_DATABASE_dir) == True:
            shutil.rmtree(CUP_UPDATING_DATABASE_dir)

    except Exception as e:

        # удаляем присланный файл
        if os.path.isfile(doc_full) == True:
            os.remove(doc_full)

        # удаляем папку процесса
        if os.path.isdir(CUP_UPDATING_DATABASE_dir) == True:
            shutil.rmtree(CUP_UPDATING_DATABASE_dir)

        otvet = f'Ошибка функции UPDATING_DATABASE: {e}'

    return otvet

def TMC_online():
    try:
        df = pd.read_csv('1.csv')
        df['dt'] = pd.to_datetime(df['dt'], format='%d.%m.%Y %H:%M:%S')
        df = df.sort_values(['ScanIt', 'dt'], ascending=[True, False])
        ScanitList = df['ScanIt'].unique()

        status_list = []
        for sc in ScanitList:
            sc = str(sc)
            reasons = df.loc[df['ScanIt'] == sc, 'Тип движения'].values
            if reasons[1] == 'Поиск экземпляров' and reasons[2] == 'МУС' and reasons[3] == 'МУС':
                status = 'ошибка'
            else: status = '-'
            
            status_list.append({sc: status})
        
        otvet = df


    except Exception as e:
        otvet = f'TMC_online: {e}'

    return otvet

