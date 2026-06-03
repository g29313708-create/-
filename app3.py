import os
import sys
import json
import re
import io
import streamlit as st
import pandas as pd

# 完整匯入 Word 與 Excel 處理套件
import docx
from docx import Document
from docx.shared import Inches
import openpyxl  

from google import genai
from google.genai import types

# 匯入 Google Drive 上傳所需套件 (若本地未安裝，系統會提示安裝)
try:
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    from googleapiclient.http import MediaIoBaseUpload
    HAS_DRIVE_LIB = True
except ImportError:
    HAS_DRIVE_LIB = False

# =====================================================================
# 1. 網頁最高配置
# =====================================================================
st.set_page_config(
    page_title="幼兒園 AI 教學週誌自動生成機",
    page_icon="🚀",
    layout="centered", 
    initial_sidebar_state="collapsed"
)

# 調整外觀，使其更有手機 App 的高質感與舒適字級
st.markdown("""
    <style>
    .main .block-container { max-width: 550px; padding-top: 2rem; padding-bottom: 2rem; }
    h1 { font-size: 24px !important; text-align: center; color: #2C3E50; }
    .stButton>button { width: 100%; border-radius: 10px; font-weight: bold; }
    </style>
""", unsafe_allow_html=True)

st.title("📱 幼兒園 AI 教學週誌自動生成機")
st.caption("專為教保老師設計的手機版智慧週誌助手，支援手機拍照即時排版與雲端同步")

# 定義本地快取檔案路徑
KEY_FILE_PATH = "stored_keys.txt"
CONFIG_FILE_PATH = "stored_config.json"       # 記憶行政資料的檔案
DRIVE_KEY_PATH = "google_drive_creds.json"    # Google Drive 服務帳戶憑證檔案

# =====================================================================
# 2. 核心邏輯：本地檔案讀寫機制 (雙向綁定優化)
# =====================================================================
def load_keys_from_local():
    """載入 AI API 金鑰"""
    keys = {"請選擇您的金鑰帳號...": ""}
    if os.path.exists(KEY_FILE_PATH):
        try:
            with open(KEY_FILE_PATH, "r", encoding="utf-8") as f:
                for line in f:
                    line = line.strip()
                    if line and "==" in line:
                        name, key_val = line.split("==", 1)
                        keys[name.strip()] = key_val.strip()
        except Exception as e:
            st.error(f"讀取本地金鑰檔失敗: {e}")
    return keys

def save_keys_to_local(key_dict):
    """儲存 AI API 金鑰"""
    try:
        with open(KEY_FILE_PATH, "w", encoding="utf-8") as f:
            for name, key_val in key_dict.items():
                if name != "請選擇您的金鑰帳號...":
                    f.write(f"{name}=={key_val}\n")
    except Exception as e:
        st.error(f"寫入本地金鑰檔失敗: {e}")

def load_config_from_local():
    """載入上次填寫過的園所老師行政資料"""
    default_config = {
        "school_name": "", "class_name": "大象班", "academic_year": "",
        "semester": "", "teacher_1": "", "teacher_2": "",
        "age_group": "", "theme_name": "", "gdrive_folder_id": ""
    }
    if os.path.exists(CONFIG_FILE_PATH):
        try:
            with open(CONFIG_FILE_PATH, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return default_config
    return default_config

def save_config_to_local(config_dict):
    """將目前的行政資料寫入本地"""
    try:
        with open(CONFIG_FILE_PATH, "w", encoding="utf-8") as f:
            json.dump(config_dict, f, ensure_ascii=False, indent=4)
        return True
    except Exception as e:
        st.error(f"儲存行政資料失敗: {e}")
        return False

# 初始化金鑰資料
if "global_api_keys" not in st.session_state:
    st.session_state.global_api_keys = load_keys_from_local()

# 利用 Session State 做動態即時欄位更新快取
if "form_data" not in st.session_state:
    st.session_state.form_data = load_config_from_local()

# =====================================================================
# 3. 雲端硬碟上傳核心函式
# =====================================================================
def upload_file_to_gdrive(file_bytes, file_name, folder_id):
    """將 Byte 檔案流上傳至指定的 Google Drive 資料夾"""
    if not HAS_DRIVE_LIB:
        return False, "未安裝雲端硬碟必要套件。請在命令提示字元執行：\npip install google-api-python-client google-auth-httplib2 google-auth-oauthlib"
    
    if not os.path.exists(DRIVE_KEY_PATH):
        return False, f"找不到雲端認證檔！請將您的 Google 服務帳戶 JSON 金鑰檔案改名為 `{DRIVE_KEY_PATH}` 並放在與本程式相同的資料夾中。"

    try:
        SCOPES = ['https://www.googleapis.com/auth/drive.file']
        creds = service_account.Credentials.from_service_account_file(DRIVE_KEY_PATH, scopes=SCOPES)
        service = build('drive', 'v3', credentials=creds)
        
        file_metadata = {
            'name': file_name,
            'parents': [folder_id] if folder_id.strip() else []
        }
        
        fh = io.BytesIO(file_bytes)
        media = MediaIoBaseUpload(fh, mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document', resumable=True)
        
        uploaded_file = service.files().create(body=file_metadata, media_body=media, fields='id').execute()
        return True, uploaded_file.get('id')
    except Exception as e:
        return False, str(e)

# =====================================================================
# 4. 行政管理區：上傳 Excel 金鑰管理
# =====================================================================
with st.expander("⚙️ 行政管理：上傳/更新金鑰 Excel 檔", expanded=False):
    uploaded_key_file = st.file_uploader(
        "請上傳金鑰紀錄 Excel 檔 (.xlsx)", 
        type=["xlsx", "xls"],
        key="key_excel_uploader"
    )

    if uploaded_key_file is not None:
        try:
            df_keys = pd.read_excel(uploaded_key_file)
            df_keys.columns = df_keys.columns.str.strip()
            
            if "名稱" in df_keys.columns and "金鑰" in df_keys.columns:
                new_keys = {"請選擇您的金鑰帳號...": ""}
                for index, row in df_keys.iterrows():
                    name = str(row["名稱"]).strip()
                    key_val = str(row["金鑰"]).strip()
                    if name and key_val and name != "nan" and key_val != "nan":
                        new_keys[name] = key_val
                
                if st.session_state.global_api_keys != new_keys:
                    save_keys_to_local(new_keys)
                    st.session_state.global_api_keys = new_keys
                    st.success(f"📋 成功載入 {len(new_keys)-1} 組金鑰紀錄！已同步儲存至系統。")
                    st.rerun()
            else:
                st.error("❌ Excel 格式錯誤！請確保表格標頭欄位包含『名稱』與『金鑰』。")
        except Exception as e:
            st.error(f"❌ 讀取金鑰 Excel 發生錯誤: {e}")

# =====================================================================
# 5. 金鑰選取
# =====================================================================
available_options = list(st.session_state.global_api_keys.keys())
selected_user = st.selectbox(
    "🔑 請選取您的金鑰帳號 (選取後自動解鎖主程式)：",
    options=available_options,
    index=0
)

current_api_key = st.session_state.global_api_keys.get(selected_user, "")

if current_api_key:
    st.success(f"🔐 已成功啟用金鑰帳號：[{selected_user}] — 週誌功能已解鎖")
else:
    st.warning("⚠️ 請先在上方下拉選單中選取您的名字或有效金鑰以開啟主程式。")

st.divider() 

# =====================================================================
# 6. 週誌生成核心功能函式
# =====================================================================
def analyze_lesson_plan_stream(file_bytes):
    doc = Document(io.BytesIO(file_bytes))
    text_content = []
    for para in doc.paragraphs:
        if para.text.strip():
            text_content.append(para.text)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                cell_text = cell.text.strip()
                if cell_text and cell_text not in text_content:
                    text_content.append(cell_text)
    return "\n".join(text_content)

def read_class_list_stream(file_bytes, file_name):
    if file_name.endswith('.xlsx'):
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
        sheet = wb.active 
        names = []
        for col in range(1, 4): 
            col_names = []
            for row in range(1, sheet.max_row + 1):
                val = sheet.cell(row=row, column=col).value
                if val:
                    val_str = str(val).strip()
                    if val_str in ["姓名", "幼生姓名", "學生姓名", "名字", "座號", "學號", "班級", "NO", "No", "id"]:
                        continue
                    if val_str.isdigit(): 
                        continue
                    if 2 <= len(val_str) <= 4:
                        col_names.append(val_str)
            if len(col_names) > len(names):
                names = col_names
        if not names:
            return "Excel 內未偵測到符合長度的幼兒姓名，由 AI 自行配置常見姓名。"
        return "、".join(names)
    elif file_name.endswith('.docx'):
        doc = Document(io.BytesIO(file_bytes))
        names = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
        return "、".join(names)
    else:
        text = file_bytes.decode('utf-8', errors='ignore')
        names = [line.strip() for line in text.splitlines() if line.strip()]
        return "、".join(names)

def split_week_and_time(week_entry_text):
    match = re.match(r'^([^\(（]+)[\(（]([^\)）]+)[\)）]', week_entry_text.strip())
    if match:
        return match.group(1).strip(), match.group(2).strip()
    return week_entry_text.strip(), ""

def generate_weekly_journal_ai(api_key, lesson_text, class_list_text, week_info, teacher_notes, student_quotes, area_notes, body_notes):
    client = genai.Client(api_key=api_key)
    prompt = f"""
    你是一位臺灣幼兒園的專業教保老師。請根據提供的「主題教案背景知識」，
    【核心任務】：請特別比對下方提供的「表單輸入教學時間」，在教案背景知識中找出日期最相符、或活動內容對應的當週核心教學活動、學習區投放與大肢體活動。
    依據該活動的教學目標、步驟與指標，結合「班級幼兒名單」與現場各式「紀錄碎片」，撰寫出一份符合『幼兒園教保活動課程大綱（新課綱）』語氣的教學週誌。

    【主題教案背景知識】:
    {lesson_text}

    【表單輸入教學時間與週別】:
    {week_info}

    【★重要★ 班級真實幼兒名單】:
    {class_list_text}
    【名單限制指令】：在生成引起的動機與發展活動的幼兒對話、互動紀錄時，請『務必且只能』從上方這份名單中隨機挑選幼兒名字放入對話中。絕對不要使用名單以外的虛構名字。

    【當週現場紀錄碎片】:
    - 老師現場觀察隨筆: {teacher_notes}
    - 幼兒真實對話碎片: {student_quotes}
    - 學習區現場隨筆: {area_notes}
    - 大肢體活動現場隨筆: {body_notes}

    ★【活動內文開頭強制令】★：
    在回傳的 JSON 內容中：
    - "引起動機" 的內文請「務必」以 「引起動機：」作為開頭。
    - "發展活動一" 的內文請「務必」以 「活動一：」作為開頭。
    - "發展活動二" 的內文請「務必」以 「活動二：」作為開頭。
    - "發展活動三" 若有內容，請「務必」以 「活動三：」作為開頭；如果沒有則保持空字串 ""。
    - "學習區" 的內文請結合「學習區現場隨筆」與教案背景，寫出專業的學習區幼兒探索與建構紀錄。
    - "大肢體活動" 的內文請結合「大肢體活動現場隨筆」，寫出當週大肢體出汗性活動或體能遊戲的歷程。

    ★【關於教學指標的指令】★：
    請在主題教案背景知識中，精準找出該當週活動所對應的「新課綱學習指標」（例如：身-大-1-1-1 動作協調...）。
    請將找到的所有相關指標，整理成一個『JSON 陣列字串』。

    請嚴打依照以下 JSON 格式回傳生成內容（請使用繁體中文，不要夾雜 markdown 標籤）：
    {{
      "主題名稱": "從教案中對應該教學時間的主題名稱",
      "活動名稱": "從教案中精準對應該教學時間的當週核心活動名稱",
      "引起動機": "引起動機：[內文]",
      "發展活動一": "活動一：[內文]",
      "發展活動二": "活動二：[內文]",
      "發展活動三": "活動三：[若有則填，若無給空字串 \"\"]",
      "學習區": "[產出專業的學習區幼兒探索觀察內文]",
      "大肢體活動": "[產出專業的大肢體活動歷程內文]",
      "對應學習指標": ["指標1", "指標2"],
      "教學省思": "結合深度教學省思..."
    }}
    """
    response = client.models.generate_content(
        model='gemini-2.5-flash',
        contents=prompt,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            temperature=0.3
        ),
    )
    return response.text

def safe_replace_paragraph_text(paragraph, replace_dict):
    inline = paragraph.runs
    if not inline: return
    full_text = "".join([r.text for r in inline])
    any_tag_found = any(tag in full_text for tag in replace_dict.keys())
    if not any_tag_found: return

    current_text = "".join([r.text for r in inline])
    for r in inline: r.text = ""  
    for tag, value in replace_dict.items():
        if tag in current_text:
            current_text = current_text.replace(tag, value)
    inline[0].text = current_text

def write_to_template_stream(template_bytes, data_json, admin_data, week_part, time_part, photo_groups):
    doc = Document(io.BytesIO(template_bytes)) if template_bytes else Document()
    
    replace_dict = {}
    for key, value in data_json.items():
        if key == "對應學習指標":
            replace_dict["{{對應學習指標}}"] = "\n\n".join(value) if isinstance(value, list) else str(value)
        else:
            replace_dict[f"{{{{{key}}}}}"] = str(value)
            
    if "活動名稱" in data_json:
        replace_dict["{{本週活動名稱}}"] = str(data_json["活動名稱"])
            
    replace_dict["{{學習區}}"] = str(data_json.get("學習區", ""))
    replace_dict["{{大肢體活動}}"] = str(data_json.get("大肢體活動", ""))
    replace_dict["{{週別}}"] = week_part
    replace_dict["{{學習時間}}"] = time_part

    for k, v in admin_data.items():
        replace_dict[f"{{{{{k}}}}}" if k != "主題名稱" else "{{主題名稱}}"] = str(v)

    for paragraph in doc.paragraphs:
        safe_replace_paragraph_text(paragraph, replace_dict)

    categories = [
        {"tags": ["{{活動照片1}}", "{{活動照片2}}", "{{活動照片3}}"], "keys": ["act_1", "act_2", "act_3"]},
        {"tags": ["{{學習區照片1}}", "{{學習區照片2}}", "{{學習區照片3}}"], "keys": ["area_1", "area_2", "area_3"]},
        {"tags": ["{{大肢體照片1}}", "{{大肢體照片2}}", "{{大肢體照片3}}"], "keys": ["body_1", "body_2", "body_3"]}
    ]

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    safe_replace_paragraph_text(p, replace_dict)
                
                for cat in categories:
                    if any(tag in cell.text for tag in cat["tags"]):
                        for p in cell.paragraphs:
                            if any(tag in p.text for tag in cat["tags"]):
                                p.text = ""
                        
                        photo_para = cell.add_paragraph()
                        for key in cat["keys"]:
                            img_bytes = photo_groups.get(key)
                            if img_bytes:
                                run = photo_para.add_run()
                                run.add_picture(io.BytesIO(img_bytes), width=Inches(1.8))
                                spacing_run = photo_para.add_run()
                                spacing_run.text = "  "
                                
    out_stream = io.BytesIO()
    doc.save(out_stream)
    return out_stream.getvalue()

# =====================================================================
# 7. 表單與手機操作介面設計
# =====================================================================

# --- 1. 園所行政基本資料 ---
with st.expander("🏫 1. 園所行政基本資料", expanded=True):
    
    if st.button("📂 載入上次儲存的行政資料", key="load_config_btn_top"):
        loaded_sc = load_config_from_local()
        st.session_state.form_data = loaded_sc
        st.toast("已成功讀取歷史紀錄，正在重新填入...", icon="🔄")
        st.rerun()

    st.markdown("---")

    school_name = st.text_input("園所名稱:", value=st.session_state.form_data.get("school_name", ""))
    class_name = st.text_input("班別 (如：大象班):", value=st.session_state.form_data.get("class_name", "大象班"))
    academic_year = st.text_input("學年 (如：115):", value=st.session_state.form_data.get("academic_year", ""))
    semester = st.text_input("學期 (如：第一學期):", value=st.session_state.form_data.get("semester", ""))
    teacher_1 = st.text_input("老師1 (主導):", value=st.session_state.form_data.get("teacher_1", ""))
    teacher_2 = st.text_input("老師2 (選填):", value=st.session_state.form_data.get("teacher_2", ""))
    age_group = st.text_input("幼兒年齡層:", value=st.session_state.form_data.get("age_group", ""))
    theme_name = st.text_input("主題名稱 (選填):", value=st.session_state.form_data.get("theme_name", ""))
    
    # 🆕 升級功能：新增指定備份的雲端硬碟資料夾 ID 欄位
    gdrive_folder_id = st.text_input("📁 Google 雲端硬碟目的資料夾 ID (選填):", value=st.session_state.form_data.get("gdrive_folder_id", ""))

    st.markdown("---")
    
    if st.button("💾 儲存目前填寫的行政資料", key="save_config_btn_bottom"):
        current_sc = {
            "school_name": school_name.strip(),
            "class_name": class_name.strip(),
            "academic_year": academic_year.strip(),
            "semester": semester.strip(),
            "teacher_1": teacher_1.strip(),
            "teacher_2": teacher_2.strip(),
            "age_group": age_group.strip(),
            "theme_name": theme_name.strip(),
            "gdrive_folder_id": gdrive_folder_id.strip()
        }
        if save_config_to_local(current_sc):
            st.session_state.form_data = current_sc
            st.success("✅ 行政資料及雲端設定已成功永久儲存！")

# --- 2. 檔案與分類照片上傳區 ---
with st.expander("📁 2. 檔案及分類照片選取", expanded=True):
    uploaded_lesson = st.file_uploader("主題教案 (docx):", type=["docx"])
    uploaded_list = st.file_uploader("班級名單 (xlsx/txt/docx):", type=["xlsx", "txt", "docx"])
    
    if uploaded_list:
        try:
            list_res = read_class_list_stream(uploaded_list.getvalue(), uploaded_list.name)
            if "未提供特定名單" in list_res or "未偵測到" in list_res:
                st.error("❌ 讀取失敗：找不到幼兒姓名欄位")
            else:
                count = len(list_res.split("、"))
                st.success(f"📊 成功讀取：已偵測到班級幼生共 {count} 人")
        except Exception as e:
            st.error(f"❌ 讀取錯誤: {str(e)}")

    uploaded_template = st.file_uploader("週誌空白範本 (docx):", type=["docx"])

    st.markdown("---")

    st.markdown("**📸 [主題活動照片] (最多3張)**")
    p_act_1 = st.file_uploader("主題活動圖 1", type=["jpg","jpeg","png"], key="pa1")
    p_act_2 = st.file_uploader("主題活動圖 2", type=["jpg","jpeg","png"], key="pa2")
    p_act_3 = st.file_uploader("主題活動圖 3", type=["jpg","jpeg","png"], key="pa3")
    
    st.markdown("**🌿 [學習區照片] (最多3張)**")
    p_area_1 = st.file_uploader("學習區圖 1", type=["jpg","jpeg","png"], key="par1")
    p_area_2 = st.file_uploader("學習區圖 2", type=["jpg","jpeg","png"], key="par2")
    p_area_3 = st.file_uploader("學習區圖 3", type=["jpg","jpeg","png"], key="par3")
    
    st.markdown("**🏃‍♂️ [大肢體照片] (最多3張)**")
    p_body_1 = st.file_uploader("大肢體圖 1", type=["jpg","jpeg","png"], key="pb1")
    p_body_2 = st.file_uploader("大肢體圖 2", type=["jpg","jpeg","png"], key="pb2")
    p_body_3 = st.file_uploader("大肢體圖 3", type=["jpg","jpeg","png"], key="pb3")

# --- 3. 紀錄碎片與多行輸入區塊 ---
with st.expander("📝 3. 當週現場紀錄碎片與觀察隨筆", expanded=True):
    raw_week_info = st.text_input("當週週別與教學時間:", value="第九週 (04月06日至04月10日)")
    teacher_notes = st.text_area("【主題活動】老師現場觀察隨筆 (日常大白話):", height=100)
    student_quotes = st.text_area("【主題活動】幼兒真實對話紀錄 (名字：說的話):", height=100)
    area_notes = st.text_area("【學習區投放】日常觀察與投放材料隨筆:", height=100)
    body_notes = st.text_area("【大肢體活動】出汗性大肌肉體能活動隨筆:", height=100)

# --- 🚀 4. 執行生成核心 ---
if st.button("🚀 開始 AI 分析並生成週誌", type="primary"):
    if not current_api_key:
        st.error("❌ 無法生成！請先在最上方的下拉選單中選擇有效的金鑰帳號。")
    elif not uploaded_lesson:
        st.warning("請選取【主題教案】檔案！")
    else:
        with st.spinner("🔮 AI 正在閱讀教案與碎片紀錄，高保真週誌產生中..."):
            try:
                current_sc = {
                    "school_name": school_name.strip(), "class_name": class_name.strip(),
                    "academic_year": academic_year.strip(), "semester": semester.strip(),
                    "teacher_1": teacher_1.strip(), "teacher_2": teacher_2.strip(),
                    "age_group": age_group.strip(), "theme_name": theme_name.strip(),
                    "gdrive_folder_id": gdrive_folder_id.strip()
                }
                save_config_to_local(current_sc)
                st.session_state.form_data = current_sc
                
                plan_text = analyze_lesson_plan_stream(uploaded_lesson.getvalue())
                class_text = read_class_list_stream(uploaded_list.getvalue(), uploaded_list.name) if uploaded_list else "未提供特定名單，由 AI 自行配置常見幼兒姓名。"
                week_part, time_part = split_week_and_time(raw_week_info)
                
                admin_data = {
                    "園所名稱": school_name.strip(), "班別": class_name.strip(), "主題名稱": theme_name.strip(), 
                    "學年": academic_year.strip(), "學期": semester.strip(), "老師1": teacher_1.strip(),
                    "老師2": teacher_2.strip(), "年齡層": age_group.strip()
                }
                
                photo_groups = {
                    "act_1": p_act_1.getvalue() if p_act_1 else None,
                    "act_2": p_act_2.getvalue() if p_act_2 else None,
                    "act_3": p_act_3.getvalue() if p_act_3 else None,
                    "area_1": p_area_1.getvalue() if p_area_1 else None,
                    "area_2": p_area_2.getvalue() if p_area_2 else None,
                    "area_3": p_area_3.getvalue() if p_area_3 else None,
                    "body_1": p_body_1.getvalue() if p_body_1 else None,
                    "body_2": p_body_2.getvalue() if p_body_2 else None,
                    "body_3": p_body_3.getvalue() if p_body_3 else None,
                }
                
                json_res = generate_weekly_journal_ai(
                    current_api_key, plan_text, class_text, raw_week_info, 
                    teacher_notes, student_quotes, area_notes, body_notes
                )
                journal_data = json.loads(json_res)
                
                template_bytes = uploaded_template.getvalue() if uploaded_template else None
                final_word_bytes = write_to_template_stream(
                    template_bytes=template_bytes,
                    data_json=journal_data,
                    admin_data=admin_data,
                    week_part=week_part,
                    time_part=time_part,
                    photo_groups=photo_groups
                )
                
                y_year = admin_data["學年"] if admin_data["學年"] else ""
                s_sem = admin_data["學期"] if admin_data["學期"] else ""
                c_cls = admin_data["班別"] if admin_data["班別"] else ""
                t_theme = admin_data["主題名稱"] if admin_data["主題名稱"] else journal_data.get("主題名稱", "主題")
                w_wk = week_part if week_part else "當週"
                filename = f"{y_year}{s_sem}{c_cls}_{t_theme}_{w_wk}週誌.docx"
                
                st.success("🎉 週誌已成功生成！請選擇下載或直接備份。")
                
                # 暫存到 session 供上傳按鈕重複使用
                st.session_state.latest_word_bytes = final_word_bytes
                st.session_state.latest_filename = filename
                
                # 按鈕 1：傳統下載按鈕
                st.download_button(
                    label="📥 下載生成的 Word 週誌 到本機",
                    data=final_word_bytes,
                    file_name=filename,
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                )
                
            except Exception as e:
                st.error(f"生成過程中發生錯誤：\n{str(e)}")

# 🆕 🚀 雲端硬碟一鍵同步區塊
if "latest_word_bytes" in st.session_state:
    st.markdown("---")
    st.markdown("### ☁️ 雲端硬碟備份與儲存空間")
    
    current_folder_id = gdrive_folder_id.strip()
    if not current_folder_id:
        st.info("💡 提示：若想使用一鍵同步功能，請先至上方『1. 園所行政基本資料』填寫您的 Google 雲端硬碟資料夾 ID 並點擊儲存。")
    else:
        if st.button("☁️ 一鍵同步上傳至指定 Google 雲端硬碟"):
            with st.spinner("正在連線至 Google 雲端硬碟，檔案傳輸中..."):
                success, msg_or_id = upload_file_to_gdrive(
                    st.session_state.latest_word_bytes,
                    st.session_state.latest_filename,
                    current_folder_id
                )
                if success:
                    st.success(f"✅ 檔案已成功同步至雲端硬碟！檔案代號 ID: {msg_or_id}")
                else:
                    st.error(f"❌ 上傳雲端硬碟失敗，原因：\n{msg_or_id}")