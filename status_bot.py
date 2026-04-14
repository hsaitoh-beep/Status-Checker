import time
import requests
from msal import PublicClientApplication
from datetime import datetime, time as dt_time
import os # フォルダ作成の確認用

# --- 設定（ステップ1でメモした値に入れ替えてください） ---
CLIENT_ID = '9b4e06b5-8d70-48ec-9f71-685d09c560ed' # AzureのクライアントID
TENANT_ID = '330819fb-719a-413e-80e4-1000f592b064' # AzureのテナントID
AUTHORITY = f"https://login.microsoftonline.com/{TENANT_ID}"
# 他人を検索・閲覧する権限だけに絞る
SCOPE = ["Presence.Read.All", "User.ReadBasic.All"]

# --- 初期設定 ---
app = PublicClientApplication(CLIENT_ID, authority=AUTHORITY) # MSALのアプリケーションオブジェクトを作成
last_status = "Available" # 前回のステータスを記憶する変数（初期値は連絡可能）
last_user = None # 前回の担当者を記憶する変数


# --- 定数 ---
# 担当者名簿
class names():
    OSAFUNE = "長船"
    KINOSHITA = "木下"
    KONNO = "昆野"
    SAITO = "齋藤"
    FUKUMITSU = "福光"
    WATANABE = "渡辺"

# グループ所属メールアドレス
GROUP_EMAIL = {
    names.OSAFUNE: "i.osafune@iforcom365.onmicrosoft.com",
    names.KINOSHITA: "s.kinoshita@iforcom365.onmicrosoft.com",
    names.KONNO: "s.konno01@iforcom365.onmicrosoft.com",
    names.SAITO: "h.saitoh@iforcom365.onmicrosoft.com",
    names.FUKUMITSU: "s.fukumitsu@iforcom365.onmicrosoft.com",
    names.WATANABE: "h.watanabe@iforcom365.onmicrosoft.com",
}


# 曜日辞書
WEEKS = {"Mon":0, "Tue":1, "Wed":2, "Thu":3, "Fri":4, "Sat":5, "Sun":6}

# teamsのステータスを日本語に変換する辞書
STATUS_DICT = {
    "Available": "🟢連絡可能",
    "Busy": "🔴取り込み中",
    "DoNotDisturb": "🔴応答不可",
    "BeRightBack": "🟡一時退席中",
    "Away": "🟡退席中",
    "Offline": "⚫オフライン"
}

# 就業時間
WORK_HOURS = {
    "start_morning": 9,
    "end_morning": 12,
    "start_afternoon": 13,
    "middle_afternoon": 15,
    "end_afternoon": 18
}

# 午後の時間帯を細かく分けるための定数
AFTERNOON_TIME = {
    "start": dt_time(13,0),
    "middle": dt_time(15,30),
    "end": dt_time(18,0)
}


# --- トークン取得メソッド ---
def get_access_token() -> str:
    """トークン取得
    
    Returns:
        str: 取得したアクセストークン
    """
    accounts = app.get_accounts()
    result = None
    
    # まずは裏側でこっそり取得を試みる
    if accounts:
        result = app.acquire_token_silent(SCOPE, account=accounts[0])
    
    # 失敗した場合（または新しい権限が必要な場合）は、ログイン画面を出す
    if not result:
        print("ログイン画面を開きます。ブラウザを確認してください...")
        result = app.acquire_token_interactive(scopes=SCOPE)
        
    return result['access_token']


# --- ステータスを取得するメソッド ---
def get_current_status(target_user,headers) -> str:
    """ステータス取得メソッド

    Args:
        target_user (str): ステータスを知りたいユーザーのメールアドレス
        headers (dict): リクエストヘッダー（アクセストークンを含む）

    Returns:
        str: 取得したステータス（失敗した場合はNone）
    """

    # --- 1段目：相手の「真のID（オブジェクトID）」を検索する ---
    print(f"🔍 {target_user} の真のIDを検索中...")
    user_url = f"https://graph.microsoft.com/v1.0/users/{target_user}"
    user_res = requests.get(user_url, headers=headers)
    
    if user_res.status_code == 200:
        real_id = user_res.json().get('id')
        print(f"✅ 真のID（オブジェクトID）を取得しました: {real_id}")
        
        # --- 2段目：真のIDを使ってステータスを取得する ---
        presence_url = f"https://graph.microsoft.com/v1.0/users/{real_id}/presence"
        pres_res = requests.get(presence_url, headers=headers)
        
        if pres_res.status_code == 200:
            current_status = pres_res.json().get('availability')
            print(f"🎉 大成功！相手のステータスは: {current_status} です。")
            return current_status
        else:
            print("❌ ステータス取得エラー")
            return None
    else:
        print(f"❌ ユーザー検索エラー: アドレスが間違っているか、存在しません ({user_res.status_code})")
        return None


# --- 担当曜日メソッド ---
def get_target_user(now: datetime) -> str:
    """担当曜日メソッド

    曜日と週数を判定して、担当者名とメールアドレスを返す

    Args:
        now (datetime): 現在の日時

    Returns:
        str: 担当者のメールアドレス
        str: 担当者の名前
    """

    # 月曜齋藤
    if now.weekday() == WEEKS["Mon"]:
        return GROUP_EMAIL[names.SAITO], names.SAITO
    # 火曜福光
    if now.weekday() == WEEKS["Tue"]:
        return GROUP_EMAIL[names.FUKUMITSU], names.FUKUMITSU
    # 水曜WS課C担当（午前：昆野、午後1：渡辺、午後2：長船）
    if now.weekday() == WEEKS["Wed"]:
        if WORK_HOURS["start_morning"] <= now.hour < WORK_HOURS["end_morning"]:
            return GROUP_EMAIL[names.KONNO], names.KONNO
        if AFTERNOON_TIME["start"] <= now.time() < AFTERNOON_TIME["middle"]:
            return GROUP_EMAIL[names.WATANABE], names.WATANABE
        else:
            return GROUP_EMAIL[names.OSAFUNE], names.OSAFUNE
    # 木曜WS課A担当（午前：長船、午後1：昆野、午後2：渡辺）
    if now.weekday() == WEEKS["Thu"]:
        if WORK_HOURS["start_morning"] <= now.hour < WORK_HOURS["end_morning"]:
            return GROUP_EMAIL[names.OSAFUNE], names.OSAFUNE
        if AFTERNOON_TIME["start"] <= now.time() < AFTERNOON_TIME["middle"]:
            return GROUP_EMAIL[names.KONNO], names.KONNO
        else:
            return GROUP_EMAIL[names.WATANABE], names.WATANABE
    # 金曜WS課B担当（午前：渡辺、午後1：昆野、午後2：長船）※金曜は午後の交代時間は15:00
    if now.weekday() == WEEKS["Fri"]:
        if WORK_HOURS["start_morning"] <= now.hour < WORK_HOURS["end_morning"]:
            return GROUP_EMAIL[names.WATANABE], names.WATANABE
        if WORK_HOURS["start_afternoon"] <= now.hour < WORK_HOURS["middle_afternoon"]:
            return GROUP_EMAIL[names.KONNO], names.KONNO
        else:
            return GROUP_EMAIL[names.OSAFUNE], names.OSAFUNE


# --- ステータスをローカルファイルに記述するメソッド（PAD連携用） ---
def update_local_file(new_status: str, target_name: str) -> None:
    """取得したステータスをローカルのテキストファイルに書き込む
    
    Args:
        new_status (str): 取得した新しいステータス
        target_name (str): ステータスを取得したユーザーの名前
    """

    send_status = STATUS_DICT.get(new_status, new_status)
    print(f"【通知】ステータスが {send_status} に変わりました！")
    
    # PADと連携するためのテキストファイルの保存先
    save_dir = r"C:\Users\h.saitoh\Documents\新人研修\電話対応"
    file_path = fr"{save_dir}\teams_status.txt"
    
    try:
        # フォルダが存在しない場合は自動で作成する（エラー防止）
        if not os.path.exists(save_dir):
            os.makedirs(save_dir)

        # ファイルを「上書きモード(w)」で開いてステータスを書き込む
        with open(file_path, "w", encoding="utf-8") as f:
            f.write(f"{target_name}: {send_status}")
        print(f"PAD連携用のファイルに状態を保存しました: {file_path}")
            
    except Exception as e:
        print(f"❌ ファイル書き込みエラー: {e}")


print("監視を開始します（9:00-18:00）...")

while True:
    now = datetime.now()

    # --- メアドの初期化 ---
    target_user = None

    # --- 業務時間内の時(9時~18時)だけAPI処理を実行 ---
    if (WORK_HOURS["start_morning"] <= now.hour < WORK_HOURS["end_morning"]) or (WORK_HOURS["start_afternoon"] <= now.hour < WORK_HOURS["end_afternoon"]):
        try:
            # トークン取得
            token = get_access_token()
            headers = {'Authorization': f'Bearer {token}'}
            # 担当者名とメールアドレスを取得
            target_user, target_name = get_target_user(now)
            # ステータスを取得
            current_status = get_current_status(target_user, headers)

            # 状態が取得できて、かつ「前回と状態が違う」または「担当者が変わった」場合に更新
            if current_status:
                if (current_status != last_status) or (target_name != last_user):
                    update_local_file(current_status, target_name)
                    last_status = current_status # 状態を更新
                    last_user = target_name # 担当者更新

        except Exception as e:
            print(f"エラー発生: {e}")
    
    time.sleep(30) # 30秒ごとにチェック