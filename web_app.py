import streamlit as st
import pandas as pd
import datetime
import io
from xlsxwriter.utility import xl_col_to_name

# --------------------------------------------------------------------
# ■ ページ基本設定
# --------------------------------------------------------------------
st.set_page_config(
    page_title="Excel_選択肢書き換えくん Web版",
    layout="centered"
)

# セッションステートの初期化
if 'pending_rules' not in st.session_state:
    st.session_state.pending_rules = []
if 'uploaded_file_name' not in st.session_state:
    st.session_state.uploaded_file_name = None
if 'df' not in st.session_state:
    st.session_state.df = None

# 大タイトル
st.markdown("""
    <div style="margin-top: 5px; margin-bottom: 0px;">
        <h1 style="font-size: 2.0rem; color: var(--text-color); font-weight: 700; border: none; padding: 0; margin: 0;">
            Excel_選択肢書き換えくん Web版
        </h1>
    </div>
""", unsafe_allow_html=True)
st.caption("指定した列の選択肢を抽出し、新しい値へ一括変換したExcelデータを作成します。")

# --------------------------------------------------------------------
# ■ 1. ファイル選択セクション
# --------------------------------------------------------------------
st.markdown("""
    <div style="border-left: 5px solid #107C41; padding-left: 10px; margin-top: 25px; margin-bottom: 10px;">
        <h2 style="font-size: 1.3rem; color: var(--text-color); font-weight: 700; margin: 0; padding: 0; border: none;">
            1. 対象ファイルのアップロード
        </h2>
    </div>
""", unsafe_allow_html=True)

uploaded_file = st.file_uploader(
    "書き換え対象のExcel（.xlsx, .xls）またはCSVファイルを選択してください",
    type=["xlsx", "xls", "csv"],
    accept_multiple_files=False
)

if uploaded_file is not None:
    # 新しいファイルがアップロードされたらデータを更新し、ルールをリセット
    if st.session_state.uploaded_file_name != uploaded_file.name:
        try:
            ext = uploaded_file.name.split('.')[-1].lower()
            if ext == "csv":
                try:
                    df = pd.read_csv(uploaded_file, encoding='utf-8-sig')
                except UnicodeDecodeError:
                    uploaded_file.seek(0)
                    df = pd.read_csv(uploaded_file, encoding='shift_jis')
            else:
                df = pd.read_excel(uploaded_file)
            
            st.session_state.df = df
            st.session_state.uploaded_file_name = uploaded_file.name
            st.session_state.pending_rules = []
            st.success(f"読み込み完了: {len(df)}行, {len(df.columns)}列")
        except Exception as e:
            st.error(f"ファイルの読み込みに失敗しました: {e}")

# データが読み込まれている場合のみ以降を表示
if st.session_state.df is not None:
    df = st.session_state.df
    all_columns = df.columns.tolist()

    # --------------------------------------------------------------------
    # ■ 2. 対象列の選択と変換ルールの設定
    # --------------------------------------------------------------------
    st.markdown("<hr style='border:0;border-top:1px solid var(--text-color);opacity:0.15;margin:20px 0;'>", unsafe_allow_html=True)
    st.markdown("""
        <div style="border-left: 5px solid #107C41; padding-left: 10px; margin-top: 0px; margin-bottom: 10px;">
            <h2 style="font-size: 1.3rem; color: var(--text-color); font-weight: 700; margin: 0; padding: 0; border: none;">
                2. 対象列の選択と変換ルールの設定
            </h2>
        </div>
    """, unsafe_allow_html=True)
    
    st.info("列を選択すると、その列に含まれる現在値（選択肢）が自動抽出されます。新しい値を入力し、予約リストに追加してください。")

    # 既に予約済みの列は選択から除外するか、表示を変える
    reserved_cols = []
    for pr in st.session_state.pending_rules:
        reserved_cols.extend(pr["cols"])
    
    available_cols = [c for c in all_columns if c not in reserved_cols]

    if not available_cols:
        st.warning("すべての列が変換ルールに予約されています。")
    else:
        selected_columns = st.multiselect(
            "対象とする列を選択してください（複数選択可）",
            options=available_cols,
            default=[]
        )

        if selected_columns:
            # 選択された列からユニーク値を抽出
            unique_vals = set()
            for col in selected_columns:
                for v in df[col].dropna().unique():
                    unique_vals.add(str(v).strip())
            
            sorted_unique_vals = sorted(list(unique_vals))

            st.markdown("<div style='margin-top: 15px; font-weight: bold;'>変換ルールの入力</div>", unsafe_allow_html=True)
            
            # 入力フォームを構築
            with st.form("rule_form"):
                col1, col2 = st.columns([1, 1])
                with col1:
                    st.markdown("**現在の選択肢 (変換前)**")
                with col2:
                    st.markdown("**新しい値 (変換後)**")
                
                input_rules = {}
                for val in sorted_unique_vals:
                    c1, c2 = st.columns([1, 1])
                    with c1:
                        st.text_input("before", value=val, key=f"before_{val}", disabled=True, label_visibility="collapsed")
                    with c2:
                        input_rules[val] = st.text_input("after", value="", key=f"after_{val}", placeholder="変換後の値を入力", label_visibility="collapsed")
                
                submitted = st.form_submit_button("現在のルールを予約リストに追加")
                
                if submitted:
                    rep_dict = {b: a.strip() for b, a in input_rules.items() if a.strip() != ""}
                    if not rep_dict:
                        st.warning("有効な変換ルール（新しい値）が入力されていません。")
                    else:
                        st.session_state.pending_rules.append({
                            "cols": selected_columns,
                            "rules": rep_dict
                        })
                        st.success("予約リストに追加しました。")
                        st.rerun()

    # --------------------------------------------------------------------
    # ■ 3. 予約リスト（ストック）の確認
    # --------------------------------------------------------------------
    if st.session_state.pending_rules:
        st.markdown("<hr style='border:0;border-top:1px solid var(--text-color);opacity:0.15;margin:20px 0;'>", unsafe_allow_html=True)
        st.markdown("""
            <div style="border-left: 5px solid #107C41; padding-left: 10px; margin-top: 0px; margin-bottom: 10px;">
                <h2 style="font-size: 1.3rem; color: var(--text-color); font-weight: 700; margin: 0; padding: 0; border: none;">
                    3. 予約リスト（ストック）
                </h2>
            </div>
        """, unsafe_allow_html=True)

        for i, pr in enumerate(st.session_state.pending_rules, 1):
            cols_str = ", ".join(pr["cols"])
            rule_str = "\n".join([f"・{b} ➡ {a}" for b, a in pr["rules"].items()])
            st.text(f"[{i}] 対象列: {cols_str}\n{rule_str}")

        if st.button("リストをクリアする"):
            st.session_state.pending_rules = []
            st.rerun()

        # --------------------------------------------------------------------
        # ■ 4. 処理実行 & ダウンロード
        # --------------------------------------------------------------------
        st.markdown("<div style='margin-top: 25px;'></div>", unsafe_allow_html=True)
        
        if st.button("予約されたルールで書き換え実行・Excel出力", type="primary", use_container_width=True):
            try:
                with st.spinner("書き換え処理を実行中..."):
                    out_df = df.copy()
                    log_data = []
                    all_cols_list = df.columns.tolist()

                    for pr in st.session_state.pending_rules:
                        cols = pr["cols"]
                        rd = pr["rules"]

                        # ログ用データの作成
                        for col in cols:
                            col_idx = all_cols_list.index(col)
                            col_alphabet = xl_col_to_name(col_idx)
                            for b, a in rd.items():
                                log_data.append({
                                    "列名（アルファベット）": col_alphabet,
                                    "列名": col,
                                    "変換前の選択肢": b,
                                    "変換後の値": a
                                })

                        # 数値型と文字列型の両方に対応する置換辞書の作成
                        fd = {}
                        for b, a in rd.items():
                            fd[b] = a
                            try:
                                num = float(b)
                                if num.is_integer():
                                    fd[int(num)] = a
                                fd[num] = a
                            except ValueError:
                                pass
                        
                        # 実際の置換処理
                        for col in cols:
                            s = out_df[col].copy()
                            if s.dtype == 'object':
                                s = s.apply(lambda x: x.strip() if isinstance(x, str) else x)
                            s = s.replace(fd)
                            
                            # 安全に数値化と文字列の維持を行う（エラー回避ロジック）
                            try:
                                s_num = pd.to_numeric(s, errors='coerce')
                                out_df[col] = s_num.fillna(s)
                            except Exception:
                                out_df[col] = s

                    # Excelファイル作成（メモリ上）
                    excel_buffer = io.BytesIO()
                    with pd.ExcelWriter(excel_buffer, engine='xlsxwriter') as writer:
                        out_df.to_excel(writer, sheet_name='書き換え後データ', index=False)
                        
                        if log_data:
                            ldf = pd.DataFrame(log_data)
                            ldf.to_excel(writer, sheet_name='変換ルールログ', index=False)
                            workbook = writer.book
                            worksheet = writer.sheets['変換ルールログ']
                            
                            worksheet.set_column('A:A', 18)
                            worksheet.set_column('B:B', 40)
                            worksheet.set_column('C:C', 30)
                            worksheet.set_column('D:D', 15)
                            
                            header_format = workbook.add_format({'bold': True, 'bg_color': '#D9E1F2', 'border': 1})
                            for col_num, value in enumerate(ldf.columns.values):
                                worksheet.write(0, col_num, value, header_format)

                    download_data = excel_buffer.getvalue()
                    now = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
                    filename = f"変換後_{now}.xlsx"

                    st.success("処理が完了しました。以下のボタンからダウンロードしてください。")
                    
                    st.download_button(
                        label="統合データをダウンロードする",
                        data=download_data,
                        file_name=filename,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )
            except Exception as e:
                st.error(f"エラーが発生しました: {e}")