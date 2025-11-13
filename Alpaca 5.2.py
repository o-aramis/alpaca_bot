#---------- библиотеки ----------
import telebot
import os
from os import path
import time
from datetime import datetime
import threading
from threading import Timer


#---------- функции
from function__SET import USER
from functions__RESPONSE import RESPONSE
from functions__LIRB import ALLO
from function__SET import TAB_INID
from functions__LIRB import INID_MAIN
from function__SET import Repeater
from function__SET import RELOAD
from functions__LIRB import REDA_GO
from functions__LIRB import ABOO_TABLO
from function__SET import KILL_REDA_ABOO


#---------- переменные из файла----------
from variables import CUP_ABOO_Tablo_dir
from variables import C_Check_doc
from variables import DOCS_dir
from variables import kanal
from variables import ChileCanal
from variables import BotToken
from variables import AlpacaPhoto

#---------- переменные ----------
bot = telebot.TeleBot(BotToken)

#завершение всех прерванных задач
RELOAD()


# Обработчик команды /start или приветствия
@bot.message_handler(commands=['start', 'help'])
def handle_start(message):
    bot.reply_to(message, "Как тебя зовут?")
    bot.send_message(kanal, 'нажали старт')



# Обработчик текстовых сообщений
@bot.message_handler(func=lambda message: message.content_type == 'text')
def handle_text(message): 
        user_id = int(message.chat.id)
        soob = str(message.text.strip())

        otvet_FULL = RESPONSE(user_id, soob, '-', '-')
        otvet_text = otvet_FULL[0]
        otvet_file = otvet_FULL[1]
        otvet_tech = otvet_FULL[2]
        
        bot.reply_to(message, otvet_text)

        if isinstance(otvet_file, str) and otvet_file != '-':
            bot.send_document(chat_id=user_id, document=open(otvet_file, 'rb'))
            if os.path.isfile(otvet_file) == True:
                os.remove(otvet_file)
        elif isinstance(otvet_file, list):
            for i in otvet_file:
                bot.send_document(chat_id=user_id, document=open(i, 'rb'))
                if os.path.isfile(i) == True:
                    os.remove(i)

        if otvet_tech != '-':
            bot.send_message(kanal, otvet_tech)

        


#------------ обработка сообщений с фотками
@bot.message_handler(content_types='photo')
def message_reply(message):
    try:
        user_id = int(message.chat.id)
        soob = str(message.caption)
        
        # сохраняем фото и определяем его имя

        now = datetime.now()
        PhotoToday_dir = AlpacaPhoto + 'AlpacaPhoto__' + now.strftime('%Y.%m.%d') + '/'

        if not os.path.isdir(PhotoToday_dir):
                os.mkdir(PhotoToday_dir)
        
        
        #сохраняем фото
        file_info = bot.get_file(message.photo[len(message.photo) - 1].file_id)
        downloaded_file = bot.download_file(file_info.file_path)
        pre_foto_name = str(user_id)+now.strftime('__%Y%m%d_%H%M_')
        src = PhotoToday_dir + file_info.file_path.replace('photos/', pre_foto_name)
        with open(src,'wb') as new_file:
            new_file.write(downloaded_file)
            new_file.close()

        foto_full_name = new_file.name
        foto_name = path.basename(foto_full_name)


        otvet_FULL = RESPONSE(user_id, soob, foto_name, '-')
        otvet_text = str(otvet_FULL[0])
        
        bot.reply_to(message, otvet_text)
        

    except Exception as e:
        bot.reply_to(message,f'Ошибка при сохнанении фото:{e}')



#------------ обработка сообщений с файлами
@bot.message_handler(content_types='document')
def message_reply(message):
    try:
        user_id = int(message.chat.id)
        soob = str(message.caption)
        now = datetime.now()

        if not os.path.isdir(DOCS_dir):
            os.mkdir(DOCS_dir)

        if message.caption == None:
            soob = '-'
        
        #сохраняем файл
        file_info = bot.get_file(message.document.file_id)
        downloaded_file = bot.download_file(file_info.file_path)
        pre_doc_name = now.strftime('%Y%m%d_%H%M%S__') + str(user_id) + '__'
        src = DOCS_dir + file_info.file_path.replace('documents/', pre_doc_name)
        
        with open(src,'wb') as new_file:
            new_file.write(downloaded_file)
            new_file.close()

        doc_full_name = new_file.name
        doc_name = path.basename(doc_full_name)

        otvet_FULL = RESPONSE(user_id, soob, '-', doc_name)
        print(doc_name)
        otvet_text = str(otvet_FULL[0])
        
        bot.reply_to(message, otvet_text)

        
    except Exception as e:
        bot.reply_to(message,f'Ошибка при сохнанении файла:{e}')



#исходные данные
def InitialData ():
    otvet = INID_MAIN()

    if isinstance(otvet, str):
        bot.send_message(kanal, otvet)

    elif otvet  != ['-','-']:
        if otvet[0] != '-':
            #bot.send_message(kanal, f'запрос фоток от {SpecName} ({SpecPodpis}), отправил  за {date_foto}')
            bot.send_message(kanal, otvet[0])

        elif otvet[1] != '-' and isinstance(otvet[1], str):
            bot.send_message(kanal, otvet[1])
            
        elif isinstance(otvet[1], list):
            otvet_list = otvet[1]
            for i in otvet_list:
                i = list(i)
                spec_id = int(i[0])
                soob = str(i[1])
                ERROR_file = str(i[2])
                kartochka = USER(spec_id)
                podpis = kartochka[1]
                bot.send_message(spec_id, soob)
                bot.send_message(kanal,f'{podpis}: {soob}')
                if ERROR_file != '-':
                    bot.send_document(chat_id=spec_id, document=open(ERROR_file, 'rb'))
                    if os.path.isfile(ERROR_file) == True:
                            os.remove(ERROR_file)
                print(soob)



def ReduiredData ():
    otvet_REDA = REDA_GO()
    if isinstance(otvet_REDA, str):
        bot.send_message(ChileCanal, otvet_REDA)
    elif otvet_REDA != ['-','-']:
        bot.send_message(ChileCanal, f'в работе/в очереди: {otvet_REDA[0]}/{otvet_REDA[1]}')
            

def СalculationCheck():
    if os.path.isfile(C_Check_doc) == True:
        otvet_C_check = open(C_Check_doc).read()
        bot.send_message(ChileCanal, otvet_C_check)
        if os.path.isfile(C_Check_doc) == True:
            os.remove(C_Check_doc)


        

def ChileTablo():
     if os.path.isdir(CUP_ABOO_Tablo_dir) == True:
        otvet_ABOO_TABLO = ABOO_TABLO()
        print(otvet_ABOO_TABLO)
        for s in otvet_ABOO_TABLO:
            bot.send_message(ChileCanal , s)
        
        KILL_REDA_ABOO()



Repeater(3, InitialData)

while True:
    try:
      bot.polling(none_stop=True, interval=0)
    except Exception as e:
        time.sleep(1)
        print(e)