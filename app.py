import os
import tempfile
import pandas as pd
import streamlit as st

from jaxa_sample_search import search_all_papers, save_xlsx


st.set_page_config(page_title="JAXA Sample Paper Finder", layout="wide")

# ==========================
# Secretsの読み込み
# ==========================

default_email = st.secrets.get("CROSSREF_MAILTO", "your_email@example.com")
default_ads_token = st.secrets.get("ADS_API_TOKEN", "")


# ==========================
# キャッシュ付き検索関数
# ==========================

@st.cache_data(show_spinner=False, ttl=3600)
def run_search_cached(date_from, date_to, email, ads_token, use_ads):
    return search_all_papers(
        date_from=date_from,
        date_to=date_to,
        email=email,
        ads_token=ads_token,
        use_crossref=True,
        use_ads=use_ads,
    )


# ==========================
# Quicklook用整形
# ==========================

def format_paper_string(record):
    year = str(record.publication_date)[:4] if record.publication_date else "n.d."
    title = str(record.title).replace("\n", " ").strip()
    journal = str(record.journal).replace("\n", " ").strip()

    if record.authors:
        return f'{record.authors} ({year}), "{title}", {journal}.'
    return f'({year}), "{title}", {journal}.'


def normalize_asteroid_label(body_value):
    """
    body_value が
    - 'Ryugu'
    - 'Bennu'
    - 'Itokawa'
    - 'Ryugu / Bennu'
    のような形でも、表示順をそろえる
    """
    order = ["Itokawa", "Ryugu", "Bennu"]
    parts = [x.strip() for x in str(body_value).split("/") if x.strip()]

    out = []
    for name in order:
        if name in parts:
            out.append(name)
    for name in parts:
        if name not in out:
            out.append(name)

    return " / ".join(out)


def matched_ids_display(record):
    if record.matched_sample_ids:
        return "; ".join(record.matched_sample_ids)
    return "No"


def build_quicklook_dataframe(records):
    rows = []

    for r in records:
        rows.append({
            "Asteroid": normalize_asteroid_label(r.body),
            "Matched sample IDs": matched_ids_display(r),
            "Paper": format_paper_string(r),
            "URL": r.url,
        })

    return pd.DataFrame(rows)


def build_summary_dataframe(records):
    """
    被り除去済み records を前提に、
    小惑星ごとの件数だけを表示する
    """
    counts = {
        "Itokawa": 0,
        "Ryugu": 0,
        "Bennu": 0,
    }

    for r in records:
        labels = [x.strip() for x in str(r.body).split("/") if x.strip()]
        for label in labels:
            if label in counts:
                counts[label] += 1

    return pd.DataFrame(
        [
            {"Asteroid": "Itokawa", "Papers": counts["Itokawa"]},
            {"Asteroid": "Ryugu", "Papers": counts["Ryugu"]},
            {"Asteroid": "Bennu", "Papers": counts["Bennu"]},
        ]
    )


# ==========================
# UI
# ==========================

st.title("JAXA Sample Paper Finder")
st.write("Ryugu / Bennu / Itokawa の試料関連論文を検索します。")
st.write("開始日と終了日を入力して、Quicklook と xlsx を生成できます。")

col1, col2 = st.columns(2)

with col1:
    date_from = st.date_input("開始日")

with col2:
    date_to = st.date_input("終了日")

email = st.text_input(
    "Crossref用メールアドレス",
    value=default_email
)

use_ads = st.checkbox(
    "ADS を使う",
    value=bool(default_ads_token)
)

ads_token = ""
if use_ads:
    ads_token = st.text_input(
        "ADS API Token",
        value=default_ads_token,
        type="password"
    )

run_button = st.button("検索を実行")

# 進捗表示エリア
progress_bar = st.progress(0, text="待機中")
status_box = st.empty()


# ==========================
# 入力チェック
# ==========================

if date_from > date_to:
    st.error("開始日は終了日以前にしてください。")
    progress_bar.empty()

elif run_button:

    if not email or "@" not in email:
        st.error("Crossref用メールアドレスを正しく入力してください。")
        progress_bar.empty()

    elif use_ads and not ads_token:
        st.error("ADSを使う場合は ADS API Token を入力してください。")
        progress_bar.empty()

    else:
        try:
            # Step 1
            progress_bar.progress(5, text="入力内容を確認しています...")
            status_box.info("Step 1/4: 入力内容の確認")

            # Step 2
            progress_bar.progress(15, text="論文検索を開始しています...")
            status_box.info("Step 2/4: Crossref / ADS を検索中")

            records, summary = run_search_cached(
                date_from=date_from,
                date_to=date_to,
                email=email,
                ads_token=ads_token,
                use_ads=use_ads,
            )

            # Step 3
            progress_bar.progress(75, text="Quicklook を作成しています...")
            status_box.info("Step 3/4: Quicklook 作成中")

            summary_df = build_summary_dataframe(records)
            quicklook_df = build_quicklook_dataframe(records)

            # Step 4
            progress_bar.progress(90, text="Excel ファイルを生成しています...")
            status_box.info("Step 4/4: xlsx 生成中")

            with tempfile.TemporaryDirectory() as tmpdir:
                output_path = save_xlsx(records, summary, tmpdir)

                with open(output_path, "rb") as f:
                    xlsx_bytes = f.read()

            progress_bar.progress(100, text="完了しました")
            status_box.success("検索が完了しました。")

            # --------------------------
            # Summary
            # --------------------------
            st.subheader("Summary")
            st.dataframe(summary_df, use_container_width=True, hide_index=True)

            # --------------------------
            # Quicklook
            # --------------------------
            st.subheader("Quicklook")

            if quicklook_df.empty:
                st.info("該当する論文は見つかりませんでした。")
            else:
                st.dataframe(
                    quicklook_df,
                    use_container_width=True,
                    hide_index=True,
                )

            # --------------------------
            # Download
            # --------------------------
            st.download_button(
                label="xlsx をダウンロード",
                data=xlsx_bytes,
                file_name=os.path.basename(output_path),
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

        except Exception as e:
            progress_bar.empty()
            status_box.empty()
            st.error(f"エラーが発生しました: {e}")