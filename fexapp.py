
from datetime import datetime, timedelta, timezone
import io
import json
import os
import time
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload
import openpyxl
from openpyxl.styles import Alignment, Font
import requests
import streamlit as st

# 強制鎖定台灣時區 (UTC+8)，確保在國外任何時區執行都不會抓錯日期
TW_TZ = timezone(timedelta(hours=8))

# 設定網頁標題與版面
st.set_page_config(page_title='三大法人期貨籌碼雲端管家', page_icon='📈', layout='centered')
st.title('📈 三大法人期貨籌碼雲端管家')
st.caption('支援全球跨區存取、自動同步 Google 雲端硬碟與本機下載')

HEADERS = {
    'User-Agent': (
        'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36'
    )
}
DRIVE_FOLDER_NAME = '期貨籌碼紀錄'
EXCEL_FILENAME = '三大法人期貨籌碼統計.xlsx'


# 1. 初始化 Google Drive API 連線（同時支援本機 credentials.json 與雲端 Secrets）
@st.cache_resource
def get_drive_service():
  domain = '.'.join(['www', 'googleapis', 'com'])
  scopes = [f'https://{domain}/auth/drive']
  base_dir = os.path.dirname(os.path.abspath(__file__))
  cred_path = os.path.join(base_dir, 'credentials.json')

  # 本機環境：讀取同目錄下的 credentials.json
  if os.path.exists(cred_path):
    creds = service_account.Credentials.from_service_account_file(
        cred_path, scopes=scopes
    )
    return build('drive', 'v3', credentials=creds)

  # 雲端環境：解析 Secrets 裡的原始 JSON
  try:
    if 'gcp_json' in st.secrets:
      info = json.loads(st.secrets['gcp_json'], strict=False)
      if 'private_key' in info:
        info['private_key'] = info['private_key'].replace('\\n', '\n').strip()
      creds = service_account.Credentials.from_service_account_info(
          info, scopes=scopes
      )
      return build('drive', 'v3', credentials=creds)
  except Exception as e:
    st.error(f'Secrets 解析失敗：{e}')

  return None


# 2. 尋找雲端硬碟中的目標資料夾與 Excel 檔案
def find_drive_items(service):
  folder_query = (
      f"name = '{DRIVE_FOLDER_NAME}' and mimeType ="
      " 'application/vnd.google-apps.folder' and trashed = false"
  )
  folders = (
      service.files().list(q=folder_query, fields='files(id, name)').execute()
  )
  folder_list = folders.get('files', [])
  if not folder_list:
    return None, None
  folder_id = folder_list[0].get('id')

  file_query = (
      f"name = '{EXCEL_FILENAME}' and '{folder_id}' in parents and trashed ="
      ' false'
  )
  files = service.files().list(q=file_query, fields='files(id, name)').execute()
  file_list = files.get('files', [])
  file_id = file_list[0].get('id') if file_list else None
  return folder_id, file_id


# 3. 抓取台灣期交所「臺股期貨(TX)」三大法人未平倉資料
def fetch_taifex_data(target_date_str):
  host = 'www.' + 'taifex.com.tw'
  path = '/cht/3/futContractsDateDown'
  target_url = 'https://' + host + path

  payload = {
      'firstDate': f'{target_date_str} 00:00',
      'lastDate': f'{target_date_str} 00:00',
      'queryStartDate': target_date_str,
      'queryEndDate': target_date_str,
      'commodityId': 'TXF',
  }
  try:
    res = requests.post(target_url, data=payload, headers=HEADERS, timeout=15)
    res.encoding = 'big5'
  except Exception:
    return None

  lines = res.text.strip().split('\n')
  if len(lines) < 4 or '查無資料' in res.text:
    return None

  data = {}
  for line in lines[1:]:
    cols = [c.strip().replace('"', '') for c in line.split(',')]
    if len(cols) > 13 and cols[1] == '臺股期貨':
      identity = cols[2]
      long_oi = int(cols[9].replace(',', ''))
      short_oi = int(cols[11].replace(',', ''))
      data[identity] = (long_oi, short_oi)
  return data if len(data) == 3 else None


# 4. 抓取證交所加權指數當日漲跌點數
def fetch_taiex_change(date_yyyymmdd):
  twse_host = 'www.' + 'twse.com.tw'
  twse_path = (
      f'/exchangeReport/MI_INDEX?response=json&date={date_yyyymmdd}&type=IND'
  )
  url = 'https://' + twse_host + twse_path
  try:
    res = requests.get(url, headers=HEADERS, timeout=15).json()
    if res.get('stat') == 'OK':
      for table in res.get('tables', []):
        for row in table.get('data', []):
          if '發行量加權股價指數' in row[0]:
            sign = -1 if '-' in row[2] else 1
            points = float(row[3].replace(',', ''))
            return round(sign * points, 2)
  except Exception:
    pass
  return None


# 5. 建立空白 Excel 範本（記憶體內操作）
def create_template_workbook():
  wb = openpyxl.Workbook()
  ws = wb.active
  ws.title = '籌碼統計'
  ws.merge_cells('A1:A2')
  ws['A1'] = '日期'
  ws.merge_cells('B1:D1')
  ws['B1'] = '多方'
  ws.merge_cells('E1:G1')
  ws['E1'] = '空方'
  ws.merge_cells('H1:H2')
  ws['H1'] = '自營商增'
  ws.merge_cells('I1:I2')
  ws['I1'] = '多方增減'
  ws.merge_cells('J1:J2')
  ws['J1'] = '空方增減'
  ws.merge_cells('K1:K2')
  ws['K1'] = '差距'
  ws.merge_cells('L1:L2')
  ws['L1'] = '預測隔日\n多空表現'
  ws.merge_cells('M1:M2')
  ws['M1'] = '實際隔日\n漲跌表現'

  sub_headers = ['', '自營商', '投信', '外資', '自營商', '投信', '外資']
  for col_idx, text in enumerate(sub_headers, start=1):
    if text:
      ws.cell(row=2, column=col_idx, value=text)
  return wb


# --- 網頁操作介面 ---
service = get_drive_service()

if not service:
  st.error(
      '⚠️ 找不到 Google Drive 憑證！請確認已將 `credentials.json` 放入資料夾或設定 Streamlit Secrets。'
  )
  st.stop()

folder_id, file_id = find_drive_items(service)

if not folder_id:
  st.error(
      f'⚠️ 在您的 Google 雲端硬碟中找不到名為「{DRIVE_FOLDER_NAME}」的資料夾，或尚未共用給服務帳戶 Email。'
  )
  st.stop()

st.success(f'✅ 已連線至 Google 雲端硬碟資料夾：**{DRIVE_FOLDER_NAME}**')

# 顯示目前台灣時間
now_tw = datetime.now(TW_TZ)
st.info(f"🕒 目前台灣標準時間：{now_tw.strftime('%Y/%m/%d %H:%M:%S')}")

# 選擇補齊天數
days_to_fetch = st.slider(
    '選擇要自動檢查並補齊的最近交易日天數（預設 1 天，初次使用可選 10 天）',
    min_value=1,
    max_value=15,
    value=1,
)

if st.button('🚀 立即更新雲端硬碟資料', type='primary'):
  with st.status('正在與台灣期交所、證交所及 Google Drive 同步...', expanded=True) as status:
    # 從雲端下載現有 Excel 或建立新檔
    if file_id:
      st.write('📥 正在從 Google 雲端硬碟讀取現有紀錄檔...')
      request = service.files().get_media(fileId=file_id)
      fh = io.BytesIO()
      downloader = MediaIoBaseDownload(fh, request)
      done = False
      while not done:
        _, done = downloader.next_chunk()
      fh.seek(0)
      wb = openpyxl.load_workbook(fh)
      if wb.active['A1'].value != '日期':
        st.write('📝 偵測到空白檔案，自動建立籌碼統計表頭...')
        wb = create_template_workbook()
    else:
      st.write('📄 雲端尚無紀錄檔，正在建立全新 Excel 表格...')
      wb = create_template_workbook()

    ws = wb.active

    # 搜尋最近 N 個交易日
    valid_records = []
    scan_range = days_to_fetch * 3 + 5
    for days_ago in range(scan_range):
      check_dt = now_tw - timedelta(days=days_ago)
      if check_dt.weekday() >= 5:
        continue
      q_date = check_dt.strftime('%Y/%m/%d')
      t_date = check_dt.strftime('%Y%m%d')
      st.write(f'🔍 查詢 {q_date} 期貨盤後資料...')
      info = fetch_taifex_data(q_date)
      if info:
        valid_records.append((q_date, t_date, info))
        if len(valid_records) >= days_to_fetch:
          break
      time.sleep(1.0)

    valid_records.reverse()
    added_count = 0

    for query_date, twse_date, taifex_info in valid_records:
      last_row = ws.max_row
      if last_row == 2:
        prev_oi = [0, 0, 0, 0, 0, 0]
        next_odd_row = 3
      else:
        prev_odd_row = last_row - 1
        existing_dates = {
            ws.cell(row=r, column=1).value for r in range(3, last_row + 1, 2)
        }
        if query_date in existing_dates:
          continue

        prev_oi = [
            ws.cell(row=prev_odd_row, column=c).value or 0 for c in range(2, 8)
        ]
        next_odd_row = last_row + 1

        change_pts = fetch_taiex_change(twse_date)
        if change_pts is not None:
          ws.cell(row=prev_odd_row, column=13, value=change_pts)
        time.sleep(0.8)

      next_even_row = next_odd_row + 1
      curr_oi = [
          taifex_info.get('自營商')[0],
          taifex_info.get('投信')[0],
          taifex_info.get('外資及陸資')[0],
          taifex_info.get('自營商')[1],
          taifex_info.get('投信')[1],
          taifex_info.get('外資及陸資')[1],
      ]

      ws.cell(row=next_odd_row, column=1, value=query_date)
      for idx, val in enumerate(curr_oi, start=2):
        ws.cell(row=next_odd_row, column=idx, value=val)

      for idx in range(6):
        diff = curr_oi[idx] - prev_oi[idx]
        cell = ws.cell(row=next_even_row, column=idx + 2, value=diff)
        if diff < 0:
          cell.font = Font(color='FF0000')

      ws[f'H{next_odd_row}'] = f'=B{next_even_row}-E{next_even_row}'
      ws[f'I{next_odd_row}'] = f'=SUM(B{next_even_row}:D{next_even_row})'
      ws[f'J{next_odd_row}'] = f'=SUM(E{next_even_row}:G{next_even_row})'
      ws[f'K{next_odd_row}'] = f'=I{next_odd_row}-J{next_odd_row}'
      ws[f'L{next_odd_row}'] = f'=IF(K{next_odd_row}>0, "多", "空")'

      for r in (next_odd_row, next_even_row):
        for c in range(1, 14):
          ws.cell(row=r, column=c).alignment = Alignment(
              horizontal='center', vertical='center'
          )
      added_count += 1

    # 將更新後的 Excel 存回記憶體並上傳覆蓋 Google 雲端硬碟
    output_buffer = io.BytesIO()
    wb.save(output_buffer)
    output_buffer.seek(0)

    media = MediaIoBaseUpload(
        output_buffer,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        resumable=True,
    )

    if file_id:
      service.files().update(fileId=file_id, media_body=media).execute()
    else:
      file_metadata = {'name': EXCEL_FILENAME, 'parents': [folder_id]}
      created = (
          service.files()
          .create(body=file_metadata, media_body=media, fields='id')
          .execute()
      )
      file_id = created.get('id')

    status.update(
        label=f'🎉 同步完成！本次新增 {added_count} 個交易日資料至 Google 雲端硬碟。',
        state='complete',
    )

# 6. 提供隨時下載最新雲端檔案至本機硬碟的按鈕
if file_id:
  st.divider()
  st.subheader('💾 下載至本機電腦 / 手機')
  request = service.files().get_media(fileId=file_id)
  download_fh = io.BytesIO()
  downloader = MediaIoBaseDownload(download_fh, request)
  done = False
  while not done:
    _, done = downloader.next_chunk()
  download_fh.seek(0)

  st.download_button(
      label='⬇️ 點此下載最新《三大法人期貨籌碼統計.xlsx》到本機',
      data=download_fh,
      file_name=EXCEL_FILENAME,
      mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  )

