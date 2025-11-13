import pandas as pd
import os
import shutil
from datetime import datetime
import time

from function__SET import ALLO_head
from function__SET import MF_head
from function__SET import AlpacaMF
from function__SET import USER
from function__SET import RELA
from function__SET import URL_MOJO_ii
from function__SET import TARO
from function__SET import MOJO
from function__SET import MOJO_DF
from function__SET import INI_CODE
from function__SET import MOJO_TARO
from function__SET import KILL_REDA_ABOO
from function__SET import COCO
from function__SET import ALRE_RepKeyList
from function__SET import DELAY_OF_PLACING
from function__SET import C_CHECK_NOTE

from variables import ALLO_doc
from variables import INID_doc
from variables import CUP_INID_dir
from variables import DOCS_dir
from variables import INID_GO_SO_doc
from variables import INID_GO_MF_doc
from variables import CUP_REDA_dir
from variables import REDA_step
from variables import ALRE_doc
from variables import CUP_ABOO_dir
from variables import ABOO_doc
from variables import ABOO_GO_doc
from variables import PARSE_MOJO_check_dir
from variables import STOP_parse_dir
from variables import CUP_REPLAY_dir
from variables import CUP_ABOO_Tablo_dir
from variables import MOJO_doc
from variables import QCS_doc
from variables import ManualRemoval_dir
from variables import Mis_mr_doc



def ALLO (user_id, message_text_list, photo, doc):
    try:
        user_id = int(user_id)
        message_text_list = list(message_text_list)
        photo = str(photo)
        doc = str(doc)
        

        if doc != '-':

            pre_data = datetime.now()
            data = pre_data.strftime('%Y-%m-%d')
            col_data = [data]
            col_spec = [user_id]
            col_key = [1000]
            col_doc = [doc]
            col_foto = ['-']
            col_comm_id = pre_data.strftime('%Y%m%d%H%M%S_000')
            
            allo_df = pd.DataFrame({'log_id': col_comm_id,'date': col_data,'spec_id': col_spec, 'key': col_key, 'object': col_doc, 'photo': col_foto})
            allo_df.to_csv(ALLO_doc, mode='a', index= False , header= False )
            print('\n\nдобавлены следующие строки для обработки\n')
            print(allo_df.to_string(index=False))

            otvet = 'файл с ошибками сохранён'


        else:
            pre_data = datetime.now()
            data = pre_data.strftime('%Y-%m-%d')
            
            pre_key = str(message_text_list[0])
            if 'cl' in pre_key:
                key = 201

            elif 'bx' in pre_key:
                key = 301
                
            else:
                key = int(pre_key)

            
            #if key == 106:
            #    otvetKey106 = Key106_for_ALLO(soob)
            #    if isinstance(otvetKey106, list):
            #        col_ii = otvetKey106
            #    else: otvet = f'нет сканитов по условию ключа {key}'

            #elif key == 107:
            #    otvetKey107 = Key107_for_ALLO(soob)
            #    if isinstance(otvetKey107, list):
            #        col_ii = otvetKey107
            #    else: otvet = f'нет сканитов по условию ключа {key}'

            #else: col_ii = lis_soob[2:]
            col_ii = message_text_list[1:]

            col_data = [data] * len(col_ii)
            col_spec = [user_id] * len(col_ii)
            col_key = [key] * len(col_ii)
            col_foto = [photo] * len(col_ii)

            col_comm_id = []
            comm_id_body = pre_data.strftime('%Y%m%d%H%M%S_')
            
            for i in range(1,len(col_ii)+1):
                if len(str(i)) == 1:
                    i_post = '00' + str(i)
                elif len(str(i)) == 2:
                    i_post = '0' + str(i)
                
                col_comm_id_i = comm_id_body + i_post
                col_comm_id.append(col_comm_id_i)
            

            allo_df = pd.DataFrame({'log_id': col_comm_id,'date': col_data,'spec_id': col_spec, 'key': col_key, 'object': col_ii, 'photo': col_foto})
            allo_df.to_csv(ALLO_doc, mode='a', index= False , header= False )
            print('\n\nдобавлены следующие строки для обработки\n')
            print(allo_df.to_string(index=False))


            otvet = f'данные по ошибке {key} сохранены'

        

    except Exception as e:
        otvet = f'Ошибка функции ALLO: {e}'

    return otvet

def INID_MAIN ():
    try:
        if os.path.isdir(CUP_INID_dir) == False:
            os.mkdir(CUP_INID_dir)

            #определяем необработанные логи из АЛЛО
            INID_df = pd.read_csv(INID_doc)
            INID_mis_list = INID_df['mis_id'].tolist()
            ALLO_log_id_fin = []
            for i in INID_mis_list:
                log_id_i = i[0:18]
                ALLO_log_id_fin.append(log_id_i)

            ALLO_df = pd.read_csv(ALLO_doc)
            GO_df = ALLO_df[~ALLO_df['log_id'].isin(ALLO_log_id_fin)]

            if len(GO_df.index) > 0:
                
                GO_log_list = GO_df['log_id'].tolist()
                GO_log_id_SO = []
                for i in GO_log_list:
                    key_pre = GO_df.loc[GO_df['log_id'] == str(i), 'key'].values
                    key = key_pre[0]
                    if key != 1000:
                        GO_log_id_SO.append(i)


                GO_SO_df = GO_df[GO_df['log_id'].isin(GO_log_id_SO)]
                GO_MF_df = GO_df[~GO_df['log_id'].isin(GO_log_id_SO)]
                print(GO_SO_df)
                print(GO_MF_df)


                if len(GO_SO_df.index) > 0:
                    GO_SO_df.to_csv(INID_GO_SO_doc, index= False)

                if len(GO_MF_df.index) > 0:
                    GO_MF_df.to_csv(INID_GO_MF_doc, index= False)

                otvet_SO = INID_SO()
                otvet_MF = INID_MF()

                otvet = [otvet_SO,otvet_MF]

            else: otvet = ['-','-']

            if os.path.isdir(CUP_INID_dir) == True:
                shutil.rmtree(CUP_INID_dir)

        else: otvet = 'КОСЯК INID: выполняется предыдущий запуск'


    except Exception as e:
        otvet = f'КОСЯК INID: {e}'

    return otvet

def INID_SO():
    try:
        if os.path.isfile(INID_GO_SO_doc) == True:
            GO_col = ALLO_head()
            GO_df = pd.read_csv(INID_GO_SO_doc)
            log_list = GO_df[GO_col[1]].tolist()

            c1 = []
            for i in log_list:
                mis_id_i = i + '000000'
                c1.append(mis_id_i)

            c2 = GO_df[GO_col[2]].tolist()
            
            c3 = []
            c3_pre = GO_df[GO_col[3]].tolist()
            for i in c3_pre:
                c3_i_pre = USER(i)
                c3_i = c3_i_pre[1]
                c3.append(c3_i)
            print(c3)

            c4 = GO_df[GO_col[4]].tolist()
            c5 = c8 = GO_df[GO_col[5]].tolist()
            c6 = GO_df[GO_col[6]].tolist()
            c7 = c9 = c10 = c11 = c12 = c13 = '-'

            GO_to_INID_df = pd.DataFrame({'1': c1, \
                                            '2': c2, \
                                            '3': c3, \
                                            '4': c4, \
                                            '5': c5, \
                                            '6': c6, \
                                            '7': c7, \
                                            '8': c8, \
                                            '9': c9, \
                                           '10': c10, \
                                           '11': c11, \
                                           '12': c12, \
                                           '13': c13})
                    
            GO_to_INID_df.to_csv(INID_doc, mode='a', index= False , header= False )
            
            stroki = len(log_list)

            otvet = f'INID_SO - {stroki}'


        else: otvet = '-'


    except Exception as e:
                otvet = f'КОСЯК INID_SO: {e}'

    return otvet

def INID_MF():
    try:
        if os.path.isfile(INID_GO_MF_doc) == True:
            GO_col = ALLO_head()
            MF_col = MF_head ()
            GO_df = pd.read_csv(INID_GO_MF_doc)
            print('это мы собираемся обрабатывать')
            print(GO_df)
            log_list = GO_df[GO_col[1]].tolist()
            otvet = []
            for log in log_list:
                
                log = str(log)
                MF_name_pre = GO_df.loc[GO_df[GO_col[1]] == log, GO_col[5]].values
                MF_name = str(MF_name_pre[0])
                file = DOCS_dir + MF_name
                print('имя файла с  путёёёёём', file)
                spec_id_pre = GO_df.loc[GO_df[GO_col[1]] == log, GO_col[3]].values
                spec_id = str(spec_id_pre[0])

                if os.path.isfile(file) == True:
                    print('вижу, что файл МФ-ки сиществует')
                    try:
                        print('началлллллллллл')
                        MF_pre_df = AlpacaMF(file)
                        #kolvo_strok_vsego = MF_pre_df[MF_col[1]].tolist()
                        print('МФ-ку прочитал')
                        print(MF_pre_df)
                        if len(MF_pre_df) > 0:
                            print('нет не больше 0!!!!!!!!!!!!!!!!!')
                            MF_df = MF_pre_df[(MF_pre_df['проверка'] == 'ок')]
                            kolvo_srtok_v_MF = len(MF_df.index)
                            print(MF_df)
                            
                            MF_NEKOR_df = MF_pre_df[(MF_pre_df['проверка'] != 'ок')]
                            MF_NEKOR_df = MF_NEKOR_df.iloc[:, 0:9]
                            #print(MF_NEKOR_df)
                            kolvo_srtok_v_MF_NEKOR = len(MF_NEKOR_df.index)
                            print(f'строк с ошибкой {kolvo_srtok_v_MF_NEKOR}')

                            file_error_name = 'EROR__' + MF_name
                            file_error_doc = DOCS_dir + file_error_name
                            print(file_error_doc)
                            if kolvo_srtok_v_MF_NEKOR > 0:
                                print('прошла родимаааааяяя!!!')
                                #shutil.copy2(MF_doc, file_error_doc)
                                #MF_NEKOR_df.to_excel(file_error_doc, mode='a', index= False , header= False)
                                MF_NEKOR_df.to_excel(file_error_doc, index= False)
                                print(MF_NEKOR_df)
                            else: file_error_doc = '-'

                            c1 = []
                            for i in range (1, kolvo_srtok_v_MF + 1):
                                prefics = str(1000000 + i)[1:]
                                c1_i = log + prefics
                                c1.append(c1_i)

                            data_pre = GO_df.loc[GO_df[GO_col[1]] == log, GO_col[2]].values
                            date = str(data_pre[0])
                            c2 = [date] * kolvo_srtok_v_MF

                            
                            user_kartochka = USER (spec_id)
                            podpis = user_kartochka[1]
                            c3 = [podpis] * kolvo_srtok_v_MF

                        
                            c4_pre = MF_df[MF_col[1]].tolist()
                            c4 = []
                            for i in c4_pre:
                                i = int(i)
                                c4.append(i)

                            c5 = [MF_name] * kolvo_srtok_v_MF 
                            c6 = MF_df[MF_col[9]].tolist()
                            c7 = MF_df[MF_col[2]].tolist()
                            c8 = MF_df[MF_col[3]].tolist()
                            c9 = MF_df[MF_col[4]].tolist()
                            c10 = MF_df[MF_col[5]].tolist()
                            c11 = MF_df[MF_col[6]].tolist()
                            c12 = MF_df[MF_col[7]].tolist()
                            c13 = MF_df[MF_col[8]].tolist()
                            print(c13)


                            strok_vsego = kolvo_srtok_v_MF + kolvo_srtok_v_MF_NEKOR

                            otvet_po_logy = [spec_id, f'MF-файл принят, строки: {kolvo_srtok_v_MF} из {strok_vsego}',file_error_doc]

                    
                        else: 
                            otvet_po_logy = [spec_id, f'не надо мне отправлять пустой шаблон','-']
                            c1 = [log + '000000']
                            c4 = int(0)
                            c2=c3=c5=c6=c7=c8=c9=c10=c11=c12=c13=['-']


                    except:
                        otvet_po_logy = [spec_id, f'не могу прочитать файл по логу {log}','-']
                        c1 = [log + '000000']
                        c4 = int(0)
                        c2=c3=c5=c6=c7=c8=c9=c10=c11=c12=c13=['-']

                else:
                    otvet_po_logy = [spec_id,f'нет файла по логу {log}','-']
                    c1 = [log + '000000']
                    c4 = int(0)
                    c2=c3=c5=c6=c7=c8=c9=c10=c11=c12=c13=['-']


                GO_to_INID_df = pd.DataFrame({'1': c1, \
                                                        '2': c2, \
                                                        '3': c3, \
                                                        '4': c4, \
                                                        '5': c5, \
                                                        '6': c6, \
                                                        '7': c7, \
                                                        '8': c8, \
                                                        '9': c9, \
                                                        '10': c10, \
                                                        '11': c11, \
                                                        '12': c12, \
                                                        '13': c13})
                        
                GO_to_INID_df.to_csv(INID_doc, mode='a', index= False , header= False )

                if os.path.isfile(file) == True:
                    os.remove(file)

                otvet.append(otvet_po_logy)

            #otvet = otvety_po_files

        else: otvet = ['-']


    except Exception as e:
        otvet = [f'КОСЯК INID_MF: {e}']

    return otvet

def REDA_GO ():
    try:
        # условие запуска: запускаем когда предыдущий запуск полностью завершен
        if os.path.isdir(CUP_REDA_dir) == True:
            otvet = ['-','-']
        
        else:
            # создаём папку процесса
            os.mkdir(CUP_REDA_dir)

            # проверяем был ли запрос на пересчёт АВОО
            if os.path.isdir(CUP_REPLAY_dir) == True:
                ABOO_RE()
                shutil.rmtree(CUP_REPLAY_dir)

            # проверяем был ли запрос на удаление ошибок
            if os.path.isdir(ManualRemoval_dir) == True:
                ABOO_MANUAL_REMOVAL()
                shutil.rmtree(ManualRemoval_dir)

            INID_df = pd.read_csv(INID_doc)
            #print(INID_df)
            now = datetime.now()
            today = now.strftime('%Y-%m-%d')
            INID_df = INID_df[INID_df['date'] == today]

            # определяем необработанные логи из INID
            ABOO_df = pd.read_csv(ABOO_doc)
            ABOO_mis_list = ABOO_df['mis_id'].tolist()
            #print(ABOO_mis_list)

            REDA_GO_df_pre = INID_df[~INID_df['mis_id'].isin(ABOO_mis_list)]
            REDA_GO_df_pre2 = REDA_GO_df_pre[~REDA_GO_df_pre['date'].isin(['-'])]
            #print('дошли до вопроса про парс')
            # если гоним без парса, то делаем без ограничения в REDA_step
            if os.path.isdir(STOP_parse_dir) == True:
                REDA_GO_df = REDA_GO_df_pre2
            else:
                #print('папки СТОП-парс нет')
                # сначала гоним rep ошибки
                RepKey_list = ALRE_RepKeyList()
                #print(RepKey_list)
                REDA_GO_rep_df = REDA_GO_df_pre2[REDA_GO_df_pre2['key'].isin(RepKey_list)]
                if len(REDA_GO_rep_df) > 0:
                    REDA_GO_df = REDA_GO_rep_df
                else:
                    REDA_GO_df = REDA_GO_df_pre2.head(REDA_step)
            

            # есть что обрабатывать?
            if len(REDA_GO_df.index) == 0:
                shutil.rmtree(CUP_REDA_dir)
                otvet = ['-','-']
                

            else:
                # создаём записку для Си-чека
                at_work = len(REDA_GO_df)
                waiting = len(REDA_GO_df_pre2) - REDA_step
                if waiting < 0:
                    waiting = 0
                time_num = int(waiting/15) + 2

                C_Check_note = f'в работе: {at_work}\nв очереди: {waiting}\nвремя: {time_num} мин'
                C_CHECK_NOTE(C_Check_note)

                # сохраняем ДФку для функции АВОО
                os.mkdir(CUP_ABOO_dir)
                #ABOO_GO_df = REDA_GO_df[REDA_GO_df['key'] != 0]
                REDA_GO_df.to_csv(ABOO_GO_doc,index= False)

                
                # работаем
                KEBO_df = pd.read_excel(ALRE_doc, sheet_name='keys')
                # делаем лист ошибок
                mis_list = REDA_GO_df['mis_id'].tolist()
                print(mis_list)

                # создаём MOJO, чтобы понять качали мы или нет
                MOJO_df = MOJO_DF()
                print(MOJO_df)
                if len(MOJO_df) == 0:
                    ii_fin_list = []
                else:
                    ii_fin_list = MOJO_df['Экземпляр'].tolist()

                MOJO_ii_list = []
                for mis_id in mis_list:
                    mis_id = str(mis_id)

                    key = RELA (REDA_GO_df, 'mis_id', mis_id, 'key')
                    key_type = RELA (KEBO_df, 'key', key, 'type')
                    print(key_type)
                    
                    if key_type == 'spa' or key_type == 'fip' or key == 0:
                        print('условие правильное')
                        ii = RELA (REDA_GO_df, 'mis_id', mis_id, 'object_id')
                        # если нет такого сканита в списке и в уже скаченных, добавляем
                        if ii not in MOJO_ii_list and ii not in ii_fin_list:
                            MOJO_ii_list.append(ii)

                
                # если парсить нечего
                if len(MOJO_ii_list) == 0:
                    ABOO()
                    #otvet = [REDA_step, 0]
                    
                # если есть
                else:
                    if os.path.isdir(STOP_parse_dir) == True:
                        ABOO()
                        shutil.rmtree(STOP_parse_dir)
                        

                    else:
                        # создаём папку процесса парсинга MOJO
                        os.mkdir(PARSE_MOJO_check_dir)
                        # создаём файлы-метки для парсинга сканитов
                        for ii in MOJO_ii_list:
                            ii = str(ii)
                            file_name = PARSE_MOJO_check_dir + 'MOJO_ii_' + ii + '.txt'
                            open(file_name, 'a').close
                        
                        # запускаем парс-распределитель
                        REDA_PARSE()

                otvet = ['-', '-']

    except Exception as e:
        otvet = f'КОСЯК REDA_GO: {e}'

    return otvet

def REDA_PARSE ():
    try:
        # создаём общий MOJO парс-лист
        MOJO_full_file_list = os.listdir(PARSE_MOJO_check_dir)
        # вычленяем список сканитов
        MOJO_ii_list = []
        for file_name in MOJO_full_file_list:
            ii = file_name[8:-4]
            MOJO_ii_list.append(ii)
        

        # если есть сканиты для MOJO парсинга
        if len(MOJO_ii_list) > 0:
            # делаем из списка сканитов ссылки и запускаем парс
            URL_MOJO_list = URL_MOJO_ii (MOJO_ii_list)
            #PARSE_MOJO_GO (URL_MOJO_list)

        
        

        # проверяем все закончилось скачивание всех MOJO-файлов
        while os.path.isdir(PARSE_MOJO_check_dir):
                MOJO_check_files_list = os.listdir(PARSE_MOJO_check_dir)

                if len(MOJO_check_files_list) == 0:
                    # если все файлы скачались
                    shutil.rmtree(PARSE_MOJO_check_dir)
                    ABOO()

                else: time.sleep(3)

        
        otvet = ['-','-']

    except Exception as e:
        otvet = [f'Ошибка функции REDA_PARSE: {e}']

    return otvet

def ABOO ():
    try: 
        # Проверяем есть ли ABOO_GO
        if os.path.isfile(ABOO_GO_doc) == False:
            otvet = ['-','-']
        
        else:
            # если есть, работаем

            #создаём базу движения товаров
            otvet_MOJO = MOJO()
            # если не получилось:
            if isinstance(otvet_MOJO, str):
                otvet = otvet_MOJO
            else:
                #опрелеляем таблицы
                ABGO_df = pd.read_csv(ABOO_GO_doc)
                if len(ABGO_df) == 0:
                    KILL_REDA_ABOO()
                #print(ABGO_df)
                KEBO_df = pd.read_excel(ALRE_doc, sheet_name='keys')
                #print(KEBO_df)
                MOJO_df = pd.read_csv(MOJO_doc)
                #print(MOJO_df)
                # определяем список ошибок
                mis_id_list = ABGO_df['mis_id'].tolist()

                # делаем лист из названий столбцов главной части АВОО

                ABOO_MAIN_ColNames = ['SKK_Sklad',\
                                        'SKK_MisDateTime',\
                                        'SKK_Process',\
                                        'SKK_MisName',\
                                        'SKK_OperatorLogin',\
                                        'SKK_Metod',\
                                        'SKK_MisIdentifier',\
                                        'SKK_MisPlace',\
                                        'SKK_Comment']
                                        #'STATUS_mis']
                
                # создаём словарь из главных столбцов
                ABOO_main_head = {'mis_id': []}
                #print(ABOO_main_head)
                for i in ABOO_MAIN_ColNames:
                    ABOO_main_head[i] = []
            

                ABOO_main_df = pd.DataFrame(ABOO_main_head)
                print(ABOO_main_df)

                ###############################################################
                ###############################################################
                for MisID in mis_id_list:
                    print('взял ошибку')

                    MisID = str(MisID)
                    print(MisID)

                    ######################################################
                    print('определим ABGO_Taro')
                    TARO_ColInHead = 'mis_id'
                    TARO_ColInVal = MisID
                    ABGO_Taro = TARO(ABGO_df, TARO_ColInHead, TARO_ColInVal)
                    print(ABGO_Taro)

                    ######################################################
                    print('ключ ошибки')
                    MisKey = ABGO_Taro['key'][0]
                    print('ключ ошибки')
                    print(MisKey)

                    ######################################################
                    print('определим KEBO_Taro')
                    TARO_ColInHead = 'key'
                    TARO_ColInVal = MisKey
                    KEBO_Taro = TARO(KEBO_df, TARO_ColInHead, TARO_ColInVal)
                    print('смотрим КЕБО Таро')
                    print(KEBO_Taro)

                    if KEBO_Taro['key'] == []:
                        ABOO_MAIN_CellsVals_list = ['ERROR: некорректный ключ ошибки'] * len(ABOO_MAIN_ColNames)

                    else:
                        ######################################################
                        print('определим MOJO_Taro')
                        MOJO_Taro = MOJO_TARO(ABGO_Taro, KEBO_Taro, MOJO_df)
                        print(MOJO_Taro)
                    
                        
                            
                            
                        #-------------------------------------------------
                        # определяем значений каждого столбца
                        ABOO_MAIN_CellsVals_list = []
                        for ABOO_main_ColName in ABOO_MAIN_ColNames:#[:-1]:
                            ####################################
                            print('определяемая ячейка:')
                            print(ABOO_main_ColName)

                            # получаем строку кодов Инигма из ключницы
                            Inigma = KEBO_Taro[ABOO_main_ColName][0]
                            print('Инигма:')
                            print(Inigma)

                            # получаем лист кодов
                            IniCode_list = INI_CODE (Inigma)
                            print(IniCode_list)
                            sub_ABOO_main_CellVall_list = []
                            # прогоняем каждый ИниКод
                            for IniCode in IniCode_list:
                                IniCode = str(IniCode)
                                Source = IniCode[:4]
                                print('источник')
                                print(Source)
                                link = IniCode[5:]
                                print('отмычка')
                                print(link)

                                if Source == 'KEBO':
                                    sub_ABOO_main_CellVal = link
                                    print(sub_ABOO_main_CellVal)

                                elif Source == 'ABGO':
                                    if link == 'primary_date_time_mis': #and ABGO_Taro[link][0] != '-':
                                        sub_ABOO_main_CellVal = datetime.strptime(ABGO_Taro[link][0], '%d.%m.%Y %H:%M:%S')
                                        sub_ABOO_main_CellVal = sub_ABOO_main_CellVal.strftime('%Y-%m-%d %H:%M:%S')
                                        print(sub_ABOO_main_CellVal)
                                    else: sub_ABOO_main_CellVal = str(ABGO_Taro[link][0])
                                    #sub_ABOO_main_CellVal = ABGO_Taro[link][0]
                                    #print(sub_ABOO_main_CellVal)

                                elif Source == 'MOTA':
                                    # определяем тип MOJO_Taro
                                    
                                    if isinstance(MOJO_Taro, dict):
                                        MOJO_Taro = dict(MOJO_Taro)
                                        sub_ABOO_main_CellVal = str(MOJO_Taro[link][0])
                                        print(sub_ABOO_main_CellVal)

                                    else:
                                        sub_ABOO_main_CellVal = str(MOJO_Taro)
                                        print(sub_ABOO_main_CellVal)

                                else: sub_ABOO_main_CellVal = 'ERROR: некорректный ключ ошибки'

                                print('похоже после этого ломается!!!')

                                sub_ABOO_main_CellVall_list.append(sub_ABOO_main_CellVal)

                                print(sub_ABOO_main_CellVal)


                                # превращаем список в строку
                                ABOO_main_CellVall = ''.join(sub_ABOO_main_CellVall_list)

            
                                print('результат')
                                print(ABOO_main_CellVall)

                            ABOO_MAIN_CellsVals_list.append(ABOO_main_CellVall)
                

                    Vals_fin = [MisID] + ABOO_MAIN_CellsVals_list
                    print('валсы видим')
                    print(Vals_fin)


                    ind = mis_id_list.index(MisID)
                    ABOO_main_df.loc[ind] = Vals_fin
                    print('воооот')
                    print(ABOO_main_df)

            
                df = ABGO_df.merge(ABOO_main_df, on="mis_id")
                print(df)
                ABOO_STATUS(df)


                otvet = ['передал в ABOO_STATUS']

    except Exception as e:

        otvet = [f'Ошибка функции ABOO: {e}']

    return otvet

def ABOO_STATUS(df):
    try:
        print('начали статусы')
        df = pd.DataFrame(df)
        mis_id_list = df['mis_id'].tolist()
        print(df)


        # определяем сцепки скк
        if os.path.isfile(QCS_doc) == True:
            SKK_df = pd.read_csv(QCS_doc)
            SKK_ConCat_list = SKK_df['concat'].tolist()
        else:
            SKK_ConCat_list = []


        # определяем сцепку АВОО за сегодня
        ABOO_df = pd.read_csv(ABOO_doc)
        now = datetime.now()
        today = now.strftime('%Y-%m-%d')
        ABOO_df = ABOO_df[(ABOO_df['date'] == today) & (ABOO_df['STATUS_mis'] != 'удалена')]
        ABOO_mis_id_list = ABOO_df['mis_id'].tolist()
        ABOO_Concat_list = []
        for ABOO_MisID in ABOO_mis_id_list:
            ABOO_MisID = str(ABOO_MisID)
            ABOO_Taro = TARO (ABOO_df,'mis_id', ABOO_MisID)
            ABOO_Id = str(ABOO_Taro['SKK_MisIdentifier'][0])
            ABOO_Pl = str(ABOO_Taro['SKK_MisPlace'][0])
            ABOO_Lo = str(ABOO_Taro['SKK_OperatorLogin'][0])
            ABOO_concat_i = ABOO_Id + ABOO_Pl + ABOO_Lo
            ABOO_Concat_list.append(ABOO_concat_i)
        
        Concat_list = [] # сцепки всех ошибок
        Status_list = []
        for MisID in mis_id_list:
            MisID = str(MisID)

            # Определим Таро для ошибки
            Taro = TARO(df, 'mis_id', MisID)
            print(Taro)

            # Определим группу просрока
            mis_key = Taro['key'][0]
            


            # определим СЦЕПКУ
            Id = str(Taro['SKK_MisIdentifier'][0])
            Pl = str(Taro['SKK_MisPlace'][0])
            Lo = str(Taro['SKK_OperatorLogin'][0])
            concat_i = Id + Pl + Lo

            #######################################
            # определяем статус ошибки
            #######################################

            if mis_key == 0:
                status_i = 'база сканитов'
            
            elif Taro['SKK_MisDateTime'][0][:5] == 'ERROR' or Taro['SKK_MisDateTime'][0][:3] == 'нет':
                status_i = Taro['SKK_MisDateTime'][0]

            elif Taro['SKK_MisDateTime'][0][:6] == 'Ошибка':
                status_i = 'ошибка Альпаки'
            
            elif concat_i in Concat_list or concat_i in ABOO_Concat_list:
                status_i = 'дубль'
            
            elif concat_i in SKK_ConCat_list:
                status_i = 'дубль по СКК'

            elif mis_key in [2101,2103,2121,2122,2131] and DELAY_OF_PLACING(Taro) == True:
                status_i = 'просрок'
            
            else: status_i = 'к выставлению'

            Concat_list.append(concat_i)
            Status_list.append(status_i)


        # добавляем столбец к ДФке и вставляем в АВОО
        df['STATUS_mis'] = Status_list
        df.to_csv(ABOO_doc, mode='a', index= False , header= False)
        print(df)

        # создаём метку для запуска Табло
        os.mkdir(CUP_ABOO_Tablo_dir)

       
        otvet = ['статусы определены']
        print(otvet)

    except Exception as e:
            otvet = f'Ошибка функции ABOO_STATUS: {e}'
            print(otvet)

    return otvet

def ABOO_TABLO():

    now = datetime.now()
    today = now.strftime('%Y-%m-%d')
    df = pd.read_csv(ABOO_doc)
    df = df[(df['date'] == today)]

    full_list = df['STATUS_mis'].tolist()
    status_list_pre = df['STATUS_mis'].unique()
    status_list = list(status_list_pre)

    if 'к выставлению' in status_list:
        status_list.remove('к выставлению')

    status_list.insert(0,'к выставлению') 


    # статусы ВСЕГО
    res_total = ['всего']
    for st in status_list:
        st = str(st)
        res_i = full_list.count(st)
        
        res_total.append(res_i)

    # по спецам

    full_list = df['spec'].tolist()
    spec_list_pre = df['spec'].unique()
    spec_list = list(spec_list_pre)

    res_po_specam_list = []
    for spec in spec_list:
        spec = str(spec)
        res_spec_i = [spec]
        for status in status_list:
            status = str(status)
            df_filt = df[(df['STATUS_mis'] == status) & (df['spec'] == spec)]
            res_i = len(df_filt)
            res_spec_i.append(res_i)
        
        res_po_specam_list.append(res_spec_i)



    soob_list = []
    for spec in range(len(res_po_specam_list)):
        spec_soob = str(res_po_specam_list[spec][0])
        for stat, row in zip(status_list, res_po_specam_list[spec][1:]):
            spec_soob = spec_soob + '\n' + str(stat) + ' - ' + str(row)

        soob_list.append(spec_soob)

    soob_list = soob_list + ['ВСЕГО ' + str(status_list[0]) + ' - ' + str(res_total[1])]



    
    return soob_list

def ABOO_RE():

    now = datetime.now()
    today = now.strftime('%Y-%m-%d')
    df = pd.read_csv(ABOO_doc)
    df = df[(df['date'] != today)]

    os.remove(ABOO_doc)
    df.to_csv(ABOO_doc, index= False)

def ABOO_MANUAL_REMOVAL():
    try:
        print('функция корректировки')
        df = pd.read_csv(ABOO_doc)
        df_list = pd.read_csv(Mis_mr_doc)
        mis_list = df_list['mis_id'].to_list()
        print(mis_list)
        df_1 = df[~df['mis_id'].isin(mis_list)]
        print(df_1)
        df_for_cor = df[df['mis_id'].isin(mis_list)]
        del df_for_cor['STATUS_mis']
        df_2 = df_for_cor
        print(df_2)
        status_list = ['удалена'] * len(df_2)
        df_2['STATUS_mis'] = status_list
        #df_2.loc[:, 'STATUS_mis'] = status_list
        #df_2.insert(-1, 'STATUS_mis', status_list)
        print(df_2)
        df_res = pd.concat([df_1, df_2])

        COCO(ABOO_doc)
        os.remove(ABOO_doc)
        df_res.to_csv(ABOO_doc, index= False)

        # создаём метку для запуска Табло
        if os.path.isdir(CUP_ABOO_dir) == False:
            os.mkdir(CUP_ABOO_dir)
        if os.path.isdir(CUP_ABOO_Tablo_dir) == False:
            os.mkdir(CUP_ABOO_Tablo_dir)
        

        otvet = '-'

    except Exception as e:
        otvet = [f'Ошибка функции ABOO_MANUAL_REMOVAL: {e}']

    return otvet