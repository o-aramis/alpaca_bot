import os
import pandas as pd
import shutil
from datetime import datetime
import time
import zipfile

from function__SET import USER
from function__SET import MODE
from function__SET import HELLO
from function__SET import ALRE_SpaKeyList
from function__SET import BELKA
from function__SET import OUT_ABOO
from function__SET import SKK
from function__SET import QCS_UPDATE
from function__SET import PHOTO
from function__SET import STOCK_SCAN
from function__SET import COMMANDS_LIST
from function__SET import KEY_INFO
from function__SET import DATA_SET_STATUS
from function__SET import POSTING_QUERY
from function__SET import DB_COMPLAINT_QUERY
from function__SET import COMPLAINT_TO_WORK
from function__SET import MANUAL_REMOVAL_LIST
from function__SET import DB_STOCKTRACK_QUERY
from function__SET import STOCK_TRACK_SET
from function__SET import LOD_JOURNAL
from function__SET import ALPACA_ARCHIVE
from function__SET import KILL_MF
from function__SET import LOD_DAILY_REPORT
from function__SET import DOC_MARK
from function__SET import UPDATING_DATABASE
from functions__LIRB import ALLO

from variables import MF_doc
from variables import SrockTrackPlan_doc
from variables import CUP_REPLAY_dir
from variables import STOP_parse_dir
from variables import CUP_QCS_UPDATE_dir
from variables import ALRE_doc
from variables import ALRE_ToGo_doc
from variables import COCO_dir
from variables import DOCS_dir
from variables import DATA_dir
from variables import MEM_dir
from variables import PLACING_doc
from variables import CPL_doc
from variables import BDR_doc
from variables import BDR_To_Work_doc
from variables import POSTING_REP_doc
from variables import BD_COMPLAINT_doc
from variables import CUP_ZIP_extract_dir
from variables import Alpaca_StockTrack


def RESPONSE(user_id, message_text, photo, doc):
    try:
        user_id = str(user_id)
        SpecName = USER(user_id)[0]
        SpecPodpis = USER(user_id)[1]

        message_text = str(message_text)
        message_text_list = message_text.split('\n')

        photo = str(photo)
        doc = str(doc)

        otvet_MODE = str(MODE (user_id, message_text_list))
        otvet_HELLO = str(HELLO (user_id, message_text_list))

        ####################################################
        # ТЕКСТОВЫЕ СООБЩЕНИЯ
        ####################################################
        # ответом являемся: текст для юзера + файл для юзера + текст для техчата

        if message_text != '-' and photo == '-' and doc == '-':

            # проверяем режим
            if otvet_MODE != '-':
                otvet = [otvet_MODE[0],'-', '-']

            # регистрация
            elif otvet_HELLO != '-':
                otvet = [otvet_HELLO[0],'-','-']

            elif os.path.isdir(CUP_QCS_UPDATE_dir) == True:
                otvet = ['я занята, идёт обновление базы СКК','-','-']

            #---ИНФА по размещению
            elif  message_text [:2] == 'ii' or message_text [:2] == 'cl':
                otvet_STOCK_SCAN = STOCK_SCAN(message_text, user_id)
                otvet = [otvet_STOCK_SCAN,'-','-']

            # проверка ключей
            elif message_text_list[0] in ALRE_SpaKeyList():
                if 'ii' in message_text:
                    otvet =  [ALLO (user_id, message_text_list, '-', '-'), '-', '-']
                else: otvet = [f'{SpecName}, это только ключ. Где сканиты??!!!', '-', '-']

            # ключи корректировки
            elif message_text_list[0] == '1':
                if len(message_text_list) > 1:
                    otvet = [MANUAL_REMOVAL_LIST(message_text_list[1:]), '-', '-']
                else: otvet = [f'{SpecName}, это только ключ. Где номера ошибок к снятию?', '-', '-']

            # белка
            elif  message_text_list[0] == 'белка':
                otvet = ['лови!', BELKA(),'-']

            # дать ВОЖЖИ
            elif  message_text_list[0] == 'вожжи':
                shutil.copy2(ALRE_doc, ALRE_ToGo_doc)
                otvet = ['лови!', ALRE_ToGo_doc,'-']

            # Книга за сегодня
            elif  message_text_list[0]  == 'книга':
                otvet_OUT_ABOO = OUT_ABOO('today')
                if otvet_OUT_ABOO != '-' and otvet_OUT_ABOO[-5:] == '.xlsx':
                    otvet = ['лови!', otvet_OUT_ABOO, '-']
                elif otvet_OUT_ABOO == '-':
                    otvet = ['за сегодня нет ошибок','-','-']
                else: otvet = [otvet_OUT_ABOO, '-','-']

            # Книга вся
            elif  message_text_list[0] == 'книга фул':
                otvet_OUT_ABOO = OUT_ABOO('full')
                if otvet_OUT_ABOO != '-' and otvet_OUT_ABOO[-5:] == '.xlsx':
                    otvet = ['лови!', otvet_OUT_ABOO, '-']
                elif otvet_OUT_ABOO == '-':
                    otvet = ['книга пуста...','-','-']
                else: otvet = [otvet_OUT_ABOO, '-','-']
                
            # запрос шаблона ошибок
            elif  message_text_list[0] == 'мф':
                shutil.copy2(MF_doc, MEM_dir + 'AlpacaMF.xlsx')
                otvet = ['лови!', MEM_dir + 'AlpacaMF.xlsx', 'запросили MisForm']

            # запрос Сток трек шаблона
            elif  message_text_list[0] == 'ст план':
                shutil.copy2(SrockTrackPlan_doc, MEM_dir + 'Alpaca_ST_plan.xlsx')
                otvet = ['лови!', MEM_dir + 'Alpaca_ST_plan.xlsx', 'запросили StockTrackPlan']

            # запрос СКК
            elif  message_text_list[0] == 'скк':
                if len(message_text_list) == 1:
                    par = 'full'
                else: par = message_text_list[1]
                
                otvet_SKK = SKK(SpecPodpis, par)
                if isinstance(otvet_SKK, str):
                    otvet = [otvet_SKK, '-', '-']
                elif otvet_SKK[0] == 0:
                    otvet = ['ошибок к выставлению нет', '-', '-']
                else:
                    mis_count = otvet_SKK[0]
                    skk_file = str(otvet_SKK[1])
                    otvet = [f'кол-во ошибок: {mis_count}', skk_file, '-']

            # запрос на пересчёт ошибок за сегодня
            elif message_text_list[0] == 'ре':
                if os.path.isdir(CUP_REPLAY_dir) == False:
                    os.mkdir(CUP_REPLAY_dir)
                    os.mkdir(STOP_parse_dir)
                    otvet = [f'{SpecName}, запрос на пересчёт ошибок принят', '-', '-']
                
                else: otvet = [f'{SpecName}, выполняется предыдущий запрос', '-', '-']

            # запрос фото
            elif  message_text_list[0] == 'фото':
                otvet_PHOTO = PHOTO(message_text_list)
                otvet = [otvet_PHOTO[0], otvet_PHOTO[1], '-']

            # справка
            elif  message_text_list[0] == 'с':
                otvet_COMMANDS_LIST = COMMANDS_LIST (message_text_list[0])
                otvet = [otvet_COMMANDS_LIST, '-', '-']

            # инфа по ключам
            elif  message_text_list[0] == 'к':
                otvet_KEY_INFO = KEY_INFO ()
                otvet = [otvet_KEY_INFO, '-', '-']

            # КИЛ
            elif  message_text_list[0] == 'кил мф':
                otvet_KILL_MF = KILL_MF ()
                otvet = [otvet_KILL_MF, '-', '-']

            # журнал ООП
            elif  message_text_list[0] == 'журнал ООП':
                otvet_LOD_JOURNAL = LOD_JOURNAL()
                otvet_text = otvet_LOD_JOURNAL[0]
                otvet_doc = otvet_LOD_JOURNAL[1]
                otvet = [otvet_text, otvet_doc, 'запросили ООП журнал']

            # отчёт ООП за дату
            #elif  message_text_list[0] == 'отчёт ООП':
            #    otvet_def = LOD_DAILY_REPORT(message_text_list)
            #    otvet = [otvet_def[0], otvet_def[1], f'Запрос на отчёт ООП от {SpecName}']

            # статус датасета
            elif  message_text_list[0] == 'дс':
                otvet_DATA_SET_STATUS = DATA_SET_STATUS ()
                otvet = [otvet_DATA_SET_STATUS, '-', '-']

            # постинг запрос
            elif  message_text_list[0] == 'постинг запрос':
                otvet_POSTING_QUERY = POSTING_QUERY ()
                if isinstance(otvet_POSTING_QUERY, str):
                    otvet = [otvet_POSTING_QUERY, '-','-']
                else:
                    otvet = [otvet_POSTING_QUERY[0], otvet_POSTING_QUERY[1], '-']

            # запрос бобру по жалобам
            elif  message_text_list[0] == 'бобёр жалобы':
                otvet_DB_COMPLAINT_QUERY = DB_COMPLAINT_QUERY ()
                if isinstance(otvet_DB_COMPLAINT_QUERY, str):
                    otvet = [otvet_DB_COMPLAINT_QUERY, '-','-']
                else:
                    otvet = [otvet_DB_COMPLAINT_QUERY[0], otvet_DB_COMPLAINT_QUERY[1], '-']

            # запрос файла жалобы в работу
            elif  message_text_list[0] == 'жалобы в работу':
                otvet_COMPLAINT_TO_WORK = COMPLAINT_TO_WORK()
                if isinstance(otvet_COMPLAINT_TO_WORK, str):
                    otvet = [otvet_COMPLAINT_TO_WORK, '-','-']
                else:
                    otvet = [otvet_COMPLAINT_TO_WORK[0], otvet_COMPLAINT_TO_WORK[1], '-']

            # StockTrack запрос бобру
            elif  message_text_list[0] == 'ст бобёр':
                otvet_DB_STOCKTRACK_QUERY = DB_STOCKTRACK_QUERY(user_id)
                if isinstance(otvet_DB_STOCKTRACK_QUERY, str):
                    otvet = [otvet_DB_STOCKTRACK_QUERY, '-','-']
                else:
                    otvet = [otvet_DB_STOCKTRACK_QUERY[0], otvet_DB_STOCKTRACK_QUERY[1], '-']

            # дай Сток трек
            elif  message_text_list[0] == 'ст':
                df = pd.read_csv(DATA_dir + user_id + '__StockTrack.csv')
                # убираем сканит и удаляем дубликаты, чтоб было по ячейкам
                del df['scanit']
                df = df.drop_duplicates()
                df.to_excel(Alpaca_StockTrack, index= False)
                otvet = ['Лови!', Alpaca_StockTrack, '-']

            # Альпака-архив
            elif  message_text_list[0] == 'архив':
                otvet_ALPACA_ARCHIVE = ALPACA_ARCHIVE()
                #otvet = [otvet_ALPACA_ARCHIVE[0], otvet_ALPACA_ARCHIVE[1], 'запросили Альпака-архив']
                otvet = [otvet_ALPACA_ARCHIVE[0], otvet_ALPACA_ARCHIVE[1], 'запросили Альпака-архив']


            
            else: otvet = [f'{SpecName}, не понимаю, что от меня требуется','-','-']


        ####################################################
        # СООБЩЕНИЯ С ФОТКОЙ
        ####################################################

        elif photo != '-' and doc == '-':
            if message_text_list[0] in ALRE_SpaKeyList() or message_text_list[0][:2] in ['cl', 'bx']:
                if 'ii' in message_text:
                    otvet = [ALLO (user_id, message_text_list, photo, doc), '-', '-']
                else: otvet = [f'{SpecName}, это только ключ. Где сканиты??!!!', '-', '-']
            else:
                otvet = [f'{SpecName}, не знаю такого ключа', '-', '-']

        ####################################################
        # СООБЩЕНИЯ С ДОКУМЕНТОМ
        ####################################################
        elif photo == '-' and doc != '-':

            # кинули файл без текста
            if message_text == '-':
                doc_full = DOCS_dir + doc
                mark = DOC_MARK(doc_full)

                if mark == 'mf':
                    otvet = [ALLO (user_id, message_text_list, photo, doc), '-', '-']

                elif mark[:6] != 'Ошибка' and mark != '-':
                    otvet = [UPDATING_DATABASE(mark, doc_full),'-',f'Обновили {mark}']

                elif mark == '-':
                    # удаляем файл
                    if os.path.isfile(doc) == True:
                        os.remove(doc)
                    otvet = ['Я не понимаю, что ты мне кидаешь', '-', '-']

                else:
                    # удаляем файл
                    if os.path.isfile(doc) == True:
                        os.remove(doc)
                    otvet = [mark,'-', '-']

            # кинули СКК на обнову
            elif message_text == 'скк':
                otvet_QCS_UPDATE = QCS_UPDATE(doc)     
                if isinstance(otvet_QCS_UPDATE, str):
                    otvet = [otvet_QCS_UPDATE, '-','-']
                else:
                    otvet = [otvet_QCS_UPDATE[0], '-','-']

            # кинули Вожжи на обнову
            elif message_text == 'вожжи':
                # делаем контрольную копию
                now = datetime.now()
                post_fix = now.strftime(' - %Y.%m.%d__%H%M')
                doc_full = DOCS_dir + doc
                if os.path.isfile(ALRE_doc) == True:
                    # если нет папки контрольной копии создаём её
                    if os.path.isdir(COCO_dir) == False:
                        os.mkdir(COCO_dir)
                    shutil.copy2(ALRE_doc, COCO_dir + 'AlpacaReins' + post_fix + '.xlsx')
                # сносим старую ставим новую
                if os.path.isfile(ALRE_doc) == True:
                    os.remove(ALRE_doc)
                
                shutil.copy2(doc_full, ALRE_doc)
                os.remove(doc_full)

                otvet = ['Ого! У меня новые вожжи!', '-','-']

            # кинули МФку на обнову
            elif message_text == 'мфка':
                # делаем контрольную копию
                now = datetime.now()
                post_fix = now.strftime(' - %Y.%m.%d__%H%M')
                doc_full = DOCS_dir + doc
                if os.path.isfile(MF_doc) == True:
                    # если нет папки контрольной копии создаём её
                    if os.path.isdir(COCO_dir) == False:
                        os.mkdir(COCO_dir)
                    shutil.copy2(MF_doc, COCO_dir + 'AlpacaMF' + post_fix + '.xlsx')
                # сносим старую ставим новую
                if os.path.isfile(MF_doc) == True:
                    os.remove(MF_doc)
                
                shutil.copy2(doc_full, MF_doc)
                os.remove(doc_full)

                otvet = ['Е-е-е! У меня новая МФ-ка!', '-','-']

            # кинули размещение
            elif message_text == 'разм':
                # удаляем старую базу
                if os.path.isfile(PLACING_doc) == True:
                    os.remove(PLACING_doc)

                # сохраняем новую сносим присланный файл
                doc_full = DOCS_dir + doc
                if doc_full[-4:] == '.zip':
                    # создаём папку для распаковки
                    if os.path.isdir(CUP_ZIP_extract_dir) == False:
                        os.mkdir(CUP_ZIP_extract_dir)

                    with zipfile.ZipFile(doc_full, "r") as myzip:
                        myzip.extractall(path=CUP_ZIP_extract_dir)
                    
                    # узнаём имя файла
                    doc_ext = os.listdir(CUP_ZIP_extract_dir)[0]
                    doc_ext_full = CUP_ZIP_extract_dir + doc_ext
                    # копируем в дата папку
                    shutil.copy2(doc_ext_full, PLACING_doc)
                    # сносим папку процесса
                    shutil.rmtree(CUP_ZIP_extract_dir)
                else:
                    shutil.copy2(doc_full, PLACING_doc)
                
                # сносим присланный файл
                os.remove(doc_full)

                otvet = ['база размещения обновлена', '-','-']

            # кинули ЖОЖ
            elif message_text == 'жож':
                # удаляем старую базу
                if os.path.isfile(CPL_doc) == True:
                    os.remove(CPL_doc)
                
                # сохраняем новую сносим присланный файл
                doc_full = DOCS_dir + doc
                shutil.copy2(doc_full, CPL_doc)
                os.remove(doc_full)

                otvet = ['Журнал обработки жалоб сохранён', '-','-']

            # кинули BDR в работу
            elif message_text == 'бдр в работу':
                doc_full = DOCS_dir + doc
                # удаляем старую базу
                if os.path.isfile(BDR_To_Work_doc) == True:
                    os.remove(BDR_To_Work_doc)
                # сохраняем новую сносим присланный файл
                shutil.copy2(doc_full, BDR_To_Work_doc)
                os.remove(doc_full)

                otvet = ['BDR в работу сохранён', '-','-']

            # кинули ПОСТИНГ-отчёт
            elif message_text == 'постинг отчёт':
                doc_full = DOCS_dir + doc
                # удаляем старую базу
                if os.path.isfile(POSTING_REP_doc) == True:
                    os.remove(POSTING_REP_doc)
                # сохраняем новую сносим присланный файл
                shutil.copy2(doc_full, POSTING_REP_doc)
                os.remove(doc_full)

                otvet = ['Постинг-отчёт сохранён', '-','-']

            # кинули выгрузка бобра по жалобам
            elif message_text == 'бобёр жалобы':
                doc_full = DOCS_dir + doc
                # удаляем старую базу
                if os.path.isfile(BD_COMPLAINT_doc) == True:
                    os.remove(BD_COMPLAINT_doc)
                # сохраняем новую сносим присланный файл
                shutil.copy2(doc_full, BD_COMPLAINT_doc)
                os.remove(doc_full)

                otvet = ['Выгрузка бобра по жалобам сохранена', '-','-']

            # кинули BDR
            elif message_text == 'ст план':
                set_file = DATA_dir + user_id + '__StockTrackPlan.xlsx'
                # удаляем старую базу
                if os.path.isfile(set_file) == True:
                    os.remove(set_file)
                
                # сохраняем новую сносим присланный файл
                doc_full = DOCS_dir + doc
                shutil.copy2(doc_full, set_file)
                os.remove(doc_full)

                otvet = [f'{SpecName}, твой StockTrackPlan сохранён', '-','-']

            # кинули выгрузку бобра по сток треку
            elif message_text == 'бобёр ст':
                print('получил файл')
                doc_full = DOCS_dir + doc
                otvet_STOCK_TRACK_SET = STOCK_TRACK_SET (user_id, doc_full)
                # сносим присланный файл
                os.remove(doc_full)

                otvet = [otvet_STOCK_TRACK_SET, '-','-']


        else:
            
            otvet = [f'{SpecName}, не понимаю, что от меня требуется','-','-']


    except Exception as e:
        otvet = [f'ОШИБКА функции RESPONSE: {e}']

    return otvet