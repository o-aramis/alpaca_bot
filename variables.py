from datetime import datetime
now = datetime.now()
num_threads = 5   #---количество потоков
REDA_step = 15

kanal = -1002452519851
#PROD
BotToken = 'prod_token'
ChileCanal = -1002408879114

#TEST
#BotToken = 'test_token'            
#ChileCanal = kanal




# Архивация
CUP_ALPACA_ARCHIVE_dir = 'C:/CUP_ALPACA_ARCHIVE/'



##############################################################
##                  Н  А  С  Т  Р  О  Й  К  И 
##############################################################
S_dir = './AlpacaSettings/'

Plag_doc = S_dir + 'Plag.txt'
ALRE_doc = S_dir + 'AlpacaReins.xlsx'
MF_doc = S_dir + 'AlpacaMF.xlsx'
SrockTrackPlan_doc = S_dir + 'Alpaca_ST_plan.xlsx'
ChileTabPattern_doc = S_dir + 'ChileTableau.xlsx'
Alpaca_for_Belka = S_dir + 'Alpaca_for_Belka.xlsx'
ABOO_OUT_doc = S_dir + 'ABOO_OUT.xlsx'
Scanit_fail_list = S_dir + 'Scanit_fail_list.xlsx'

# -------- СКК
QCS_pattern_doc = S_dir + 'QCS_pattern.xlsx'
ComplaintToWork_pattern_doc = S_dir + 'ComplaintToWork_pattern.xlsx'
# -------- SQL-запросы
SQL_queries_dir = S_dir + 'SQL_queries/'
DB_Complaint_To_Work_dir = SQL_queries_dir + 'DB_Complaint_To_Work/'
DB_Complaint_To_Work__1_doc = DB_Complaint_To_Work_dir + 'DB_Complaint_To_Work__1.txt'
DB_Complaint_To_Work__2_doc = DB_Complaint_To_Work_dir + 'DB_Complaint_To_Work__2.txt'


#############################################################
##                         Ф   А   Й   Л   Ы
#############################################################
F_dir = './AlpacaFiles/'
COCO_dir = F_dir + '__COCO/'


# -------------- Г  Л  А  В  Н  О  Е -----------------------
AlpacaFilesMain_dir = F_dir + '_main/'
ALLO_doc = AlpacaFilesMain_dir + 'AlpacaLogs.csv'
INID_doc = AlpacaFilesMain_dir + 'AlpacaInitialData.csv'
REDA_doc = AlpacaFilesMain_dir + 'AlpacaRequiredData.csv'
ABOO_doc = AlpacaFilesMain_dir + 'AlpacaBook.csv'



# -------------- ДАННЫЕ ------------------------------------
DATA_dir = F_dir + 'data/'
QCS_doc = DATA_dir + 'QCS.csv'    # СКК
PLACING_doc = DATA_dir + 'Placing.csv'
CPL_doc = DATA_dir + 'CPL.xlsx' # ЖОЖ
BDR_doc = DATA_dir + 'BDR.xlsx'
BDR_To_Work_doc = DATA_dir + 'BDR_To_Work.xlsx'
POSTING_REP_doc = DATA_dir + 'POSTING_REP.xlsx'
BD_COMPLAINT_doc = DATA_dir + 'DB_complaint.csv'
SS_DBR_REGISTRY_doc = DATA_dir + 'SS_DBR_REGISTRY.csv'



# -------------- ДОКУМЕНТЫ ---------------------------------
DOCS_dir = F_dir + 'docs/'
MOJO_dir = DOCS_dir + 'mojo/'



# -------------- П А М Я Т Ь -------------------------------
MEM_dir = F_dir + 'memory/'

ALRE_ToGo_doc = MEM_dir + 'AlpacaReins.xlsx'
TovarForCell = MEM_dir + 'tovar_for_cell.txt'
CUP_QCS_UPDATE_dir = MEM_dir + 'CUP_QCS_UPDATE/'
CUP_UPDATING_DATABASE_dir = MEM_dir + 'CUP_UPDATING_DATABASE/'
STOP_parse_dir = MEM_dir + 'STOP_parse/'
ManualRemoval_dir = MEM_dir + 'ManualRemoval/'
Mis_mr_doc = ManualRemoval_dir + 'mis_mr.csv'
Alpaca_StockTrack = MEM_dir + 'Alpaca_StockTrack.xlsx'

# вводные данные
CUP_INID_dir = MEM_dir + 'CUP_INID/'
INID_GO_SO_doc = CUP_INID_dir + 'GO_SO.csv'
INID_GO_MF_doc = CUP_INID_dir + 'GO_MF.csv'

# необходимые данные
CUP_REDA_dir = MEM_dir + 'CUP_REDA/'
REDA_GO_doc = CUP_REDA_dir + 'REDA_GO.csv'
REDA_dt_ii_list_doc = CUP_REDA_dir + 'dt_ii_list.csv'
MOJO_ii_list_doc = CUP_REDA_dir + 'MOJO_ii_list.csv'
PARSE_fail_doc = CUP_REDA_dir + 'PARSE_fail.xlsx'
PARSE_MOJO_check_dir = CUP_REDA_dir + 'PARSE_MOJO_check/'
C_Check_doc = CUP_REDA_dir + 'C_Check.txt'

# книга
CUP_ABOO_dir = MEM_dir + 'CUP_ABOO/'
CUP_ABOO_Tablo_dir = CUP_ABOO_dir + 'ABOO_Tablo/'
CUP_ABOO_start = CUP_ABOO_dir + 'ABOO_start/'
ABOO_GO_doc = CUP_ABOO_dir + 'ABOO_GO.csv'
MOJO_doc = CUP_ABOO_dir + 'MOJO.csv'
ChileTab_doc = CUP_ABOO_dir + 'ChileTableau.xlsx'
ChileScreenshot_doc = CUP_ABOO_dir + 'screenshot.png'

# пересчёт
CUP_REPLAY_dir = MEM_dir + 'CUP_REPLAY/'
CUP_REPLAY_reparse = CUP_REPLAY_dir + 'CUP_REPLAY_reparse/'
CUP_REPLAY_reaboo = CUP_REPLAY_dir + 'CUP_REPLAY_reaboo/'
CUP_REPLAY_reaboo_full = CUP_REPLAY_dir + 'CUP_REPLAY_reaboo_full/'

# жалобы в работу
CUP_COMPLAINT_TO_WORK_dir = MEM_dir + 'CUP_COMPLAINT_TO_WORK/'

# ZIP распаковка
CUP_ZIP_extract_dir = MEM_dir + 'CUP_ZIP_extract/'




# -------------- Ф  О  Т  О -------------------------------------
AlpacaPhoto = F_dir + 'photos/'
