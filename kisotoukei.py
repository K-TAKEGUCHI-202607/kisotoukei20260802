import io
import matplotlib.pyplot as plt
import pandas as pd
import streamlit as st

# ページの設定
st.set_page_config(page_title="基礎統計アプリ", layout="wide")


# ==========================================
# 1. パスワード認証機能
# ==========================================
def check_password():
  # パスワード入力状態を管理
  if "password_correct" not in st.session_state:
    st.session_state["password_correct"] = False

  if not st.session_state["password_correct"]:
    st.warning(
        "このアプリは特定の人だけが利用できます。パスワードを入力してください。"
    )
    pwd = st.text_input("パスワード", type="password")

    if pwd:
      # Secretsに登録したパスワードと一致するか確認
      if pwd == st.secrets["APP_PASSWORD"]:
        st.session_state["password_correct"] = True
        st.rerun()  # 画面を再読み込みしてアプリ本体を表示
      else:
        st.error("パスワードが間違っています。")
    return False
  return True


# パスワードが一致しない場合はここで処理を中断
if not check_password():
  st.stop()


# ==========================================
# アプリ本体の処理
# ==========================================
st.title("📊 基礎統計アプリ")
st.write(
    "エクセルファイルをアップロードして、データの選択や各種グラフ（棒グラフ、折れ線グラフ、円グラフ、ヒストグラム）の作成、実行コードの確認が行えます。"
)

# 機能要件１：エクセルファイルのアップロード欄
uploaded_file = st.file_uploader(
    "エクセルファイルをアップロードしてください", type=["xlsx", "xls"]
)

# エクセルファイル構造に関する補説欄（ガイド）
with st.expander(
    "ℹ️ 正しく分析を行うためのエクセルファイル構造について（確認用ガイド）"
):
  st.markdown(
      "正しく分析を行うために、エクセルファイルが以下の構造になっているかご確認ください：\n"
      "* **1行目（ヘッダー行）**: 各質問の項目名（例：`Q1`, `Q2`, `Q5` ...）をセットしてください。\n"
      "* **A列（1列目）**: 児童名（またはID・名前など）をセットしてください。\n"
      "* **2行目以降**: それぞれの質問に対する選択番号（数値）を入力してください。"
  )

if uploaded_file is not None:
  try:
    # エクセルファイルの読み込み
    excel_file = pd.ExcelFile(uploaded_file)
    sheet_names = excel_file.sheet_names

    # 機能要件２：読み込むシートの選択欄
    selected_sheet = st.selectbox("読み込むシートを選択してください", sheet_names)

    # データの読み込み
    df = pd.read_excel(uploaded_file, sheet_name=selected_sheet)

    # 機能要件３：エクセルファイルのデータプレビュー画面
    st.subheader("📋 データプレビュー")
    st.dataframe(df.head(10))
    st.write(f"総行数: {df.shape[0]}, 総列数: {df.shape[1]}")

    # 機能要件４：統計を行う行と列の選択欄
    st.subheader("⚙️ 統計・グラフの設定")
    col1, col2 = st.columns(2)

    with col1:
      all_columns = df.columns.tolist()
      selected_columns = st.multiselect(
          "使用する列を選択してください（※グラフの種類によって必要な数が異なります）",
          all_columns,
      )

    with col2:
      # 機能要件５：統計選択欄（グラフの種類）
      graph_type = st.selectbox(
          "作成するグラフの種類を選択してください",
          ["棒グラフ", "折れ線グラフ", "円グラフ", "ヒストグラム"],
      )

    # グラフの編集・詳細設定欄
    st.write("✏️ **グラフの編集（軸ラベル・項目名・目盛り・凡例）**")

    edit_col1, edit_col2 = st.columns(2)
    with edit_col1:
      custom_title = st.text_input(
          "グラフのタイトル",
          value=st.session_state.get("custom_title", "基礎統計グラフ"),
          key="input_title",
      )
      custom_xlabel = st.text_input(
          "X軸ラベル（項目名など）",
          value=st.session_state.get("custom_xlabel", ""),
          key="input_xlabel",
      )
      custom_ylabel = st.text_input(
          "Y軸ラベル（目盛り単位など）",
          value=st.session_state.get("custom_ylabel", ""),
          key="input_ylabel",
      )

    with edit_col2:
      show_legend = st.checkbox(
          "凡例（レジェンド）を表示する",
          value=st.session_state.get("show_legend", True),
          key="input_legend_check",
      )

      # 印刷用白黒テクスチャモードのチェックボックス
      bw_mode = st.checkbox(
          "印刷用白黒モードにする（テクスチャ・網掛けで判別）",
          value=st.session_state.get("bw_mode", False),
          key="input_bw_mode",
      )

      # 凡例パターンの定義
      legend_patterns = {
          "カスタム（自由入力）": "",
          "パターンA（同意：非常にそう思う〜全くそう思わない）": (
              "非常にそう思う,ややそう思う,どちらともいえない,あまりそう思わない,全くそう思わない"
          ),
          "パターンB（同意：強くそう思う〜全くそう思わない）": (
              "強くそう思う,ややそう思う,どちらともいえない,あまりそう思わない,全くそう思わない"
          ),
          "パターンC（同意：当てはまる〜全く当てはまらない）": (
              "当てはまる,やや当てはまる,ふつう,あまり当てはまらない,全く当てはまらない"
          ),
          "パターンD（同意：全くあてはまる〜全く当てはまらない）": (
              "全くあてはまる,やや当てはまる,どちらともいえない,あまり当てはまらない,全く当てはまらない"
          ),
          "パターンE（満足度：非常に満足している〜全く満足していない）": (
              "非常に満足している,やや満足している,どちらともいえない,あまり満足していない,全く満足していない"
          ),
      }


      # プルダウンが変更された時にテキストボックスのステートを更新するコールバック関数
      def update_legend_from_dropdown():
        selected_name = st.session_state["input_pattern_select"]
        if legend_patterns[selected_name]:
          st.session_state["input_legend_label"] = legend_patterns[
              selected_name
          ]


      selected_pattern_name = st.selectbox(
          "よく使う凡例パターンを選択",
          list(legend_patterns.keys()),
          key="input_pattern_select",
          on_change=update_legend_from_dropdown,
      )

      legend_label = st.text_input(
          "凡例の項目名（カンマ区切りで個別指定）",
          value=st.session_state.get("legend_label", ""),
          key="input_legend_label",
      )

      st.info(
          "💡 **凡例の入力方法**\n"
          "・上のプルダウンから一般的なパターンを選択すると自動入力されます。\n"
          "・直接文字を入力・修正することも可能です。\n"
          "・複数の凡例を個別に分けたい場合は、**カンマ（,）区切り**で入力してください。"
      )

      enable_ylim = st.checkbox(
          "Y軸の表示範囲（最小値・最大値）を指定する",
          value=st.session_state.get("enable_ylim", False),
          key="input_ylim_check",
      )

    if enable_ylim:
      lim_col1, lim_col2 = st.columns(2)
      with lim_col1:
        y_min = st.number_input(
            "Y軸 最小値",
            value=st.session_state.get("y_min", 0.0),
            key="input_ymin",
        )
      with lim_col2:
        y_max = st.number_input(
            "Y軸 最大値",
            value=st.session_state.get("y_max", 100.0),
            key="input_ymax",
        )

    # 入力値をsession_stateに保存
    st.session_state["custom_title"] = custom_title
    st.session_state["custom_xlabel"] = custom_xlabel
    st.session_state["custom_ylabel"] = custom_ylabel
    st.session_state["show_legend"] = show_legend
    st.session_state["bw_mode"] = bw_mode
    st.session_state["legend_label"] = legend_label
    st.session_state["enable_ylim"] = enable_ylim
    if enable_ylim:
      st.session_state["y_min"] = y_min
      st.session_state["y_max"] = y_max

    # グラフの大きさを調整する設定
    st.write("🔍 **グラフの大きさ・表示調整**")
    size_col1, size_col2, size_col3 = st.columns(3)
    with size_col1:
      fig_width = st.slider(
          "グラフの幅（インチ）", min_value=4, max_value=12, value=7
      )
    with size_col2:
      fig_height = st.slider(
          "グラフの高さ（インチ）", min_value=3, max_value=8, value=4
      )
    with size_col3:
      display_width_percent = st.slider(
          "画面表示サイズ（%）", min_value=30, max_value=100, value=80, step=5
      )

    # 文字書式の設定欄（フォント種類・各サイズ）
    st.write("🔤 **文字書式の設定（フォント・大きさ）**")
    font_col1, font_col2 = st.columns(2)
    with font_col1:
      font_family = st.selectbox(
          "フォントの種類",
          [
              "MS ゴシック",
              "MS 明朝",
              "Arial",
              "Meiryo",
              "Yu Gothic",
              "Hiragino Sans",
              "DejaVu Sans",
          ],
          index=0,
      )
      title_fontsize = st.slider(
          "タイトルの文字サイズ", min_value=8, max_value=24, value=12
      )
    with font_col2:
      label_fontsize = st.slider(
          "軸ラベルの文字サイズ", min_value=8, max_value=20, value=10
      )
      tick_fontsize = st.slider(
          "目盛り・凡例の文字サイズ", min_value=6, max_value=16, value=9
      )

    # 機能要件６：実行ボタン
    if st.button("グラフを描画する"):
      if not selected_columns:
        st.warning("少なくとも1つの列を選択してください。")
      else:
        fig, ax = plt.subplots(figsize=(fig_width, fig_height))

        # フォントの設定反映
        plt.rcParams["font.sans-serif"] = [
            font_family,
            "MS Gothic",
            "MS Mincho",
            "Meiryo",
            "Yu Gothic",
            "Hiragino Sans",
            "DejaVu Sans",
        ]

        # 実行コードの記録用
        code_str = "import pandas as pd\nimport matplotlib.pyplot as plt\n\n"
        code_str += f'df = pd.read_excel("{uploaded_file.name}", sheet_name="{selected_sheet}")\n'
        code_str += f"fig, ax = plt.subplots(figsize=({fig_width}, {fig_height}))\n"
        code_str += f'plt.rcParams["font.sans-serif"] = ["{font_family}", "MS Gothic", "MS Mincho"]\n\n'

        texture_hatches = ["//", "\\\\", "||", "--", "++", "xx", "oo", ".."]

        try:
          # 各グラフの描画ロジック ＆ 編集項目の反映
          if graph_type == "棒グラフ":
            if len(selected_columns) >= 2:
              x_col = selected_columns[0]
              y_col = selected_columns[1]
              grouped_df = df.groupby(x_col)[y_col].sum()

              plot_label = (
                  legend_label if legend_label else (y_col if y_col else "値")
              )
              grouped_df.plot(
                  kind="bar",
                  ax=ax,
                  label=plot_label,
                  xlabel=custom_xlabel if custom_xlabel else x_col,
                  ylabel=custom_ylabel if custom_ylabel else y_col,
                  color="white" if bw_mode else None,
                  edgecolor="black",
              )
              if bw_mode:
                for i, bar in enumerate(ax.patches):
                  bar.set_hatch(texture_hatches[i % len(texture_hatches)])

              code_str += f'grouped_df = df.groupby("{x_col}")["{y_col}"].sum()\n'
              code_str += f'grouped_df.plot(kind="bar", ax=ax, label="{plot_label}", color="white" if bw_mode else None, edgecolor="black")\n'
            else:
              col = selected_columns[0]
              counts = df[col].value_counts().sort_index()
              if legend_label:
                custom_labels = [l.strip() for l in legend_label.split(",")]
                mapped_index = []
                for val in counts.index:
                  idx = int(val) - 1
                  if 0 <= idx < len(custom_labels):
                    mapped_index.append(custom_labels[idx])
                  else:
                    mapped_index.append(str(val))
                counts.index = mapped_index

              counts.plot(
                  kind="bar",
                  ax=ax,
                  edgecolor="black",
                  legend=False,
                  xlabel=custom_xlabel if custom_xlabel else col,
                  ylabel=(
                      custom_ylabel if custom_ylabel else "データ数（頻度）"
                  ),
                  color="white" if bw_mode else None,
              )
              if bw_mode:
                for i, bar in enumerate(ax.patches):
                  bar.set_hatch(texture_hatches[i % len(texture_hatches)])
              plt.xticks(rotation=0)

              code_str += f'counts = df["{col}"].value_counts().sort_index()\n'
              code_str += f'counts.index = {[l.strip() for l in legend_label.split(",")] if legend_label else list(counts.index)}\n'
              code_str += 'counts.plot(kind="bar", ax=ax, edgecolor="black", legend=False, color="white" if bw_mode else None)\n'
              code_str += 'plt.xticks(rotation=0)\n'

          elif graph_type == "折れ線グラフ":
            if len(selected_columns) >= 2:
              x_col = selected_columns[0]
              y_col = selected_columns[1]
              plot_label = (
                  legend_label if legend_label else (y_col if y_col else "値")
              )
              line_color = "black" if bw_mode else None
              df.plot(
                  kind="line",
                  x=x_col,
                  y=y_col,
                  ax=ax,
                  marker="o",
                  label=plot_label,
                  color=line_color,
                  linestyle="--" if bw_mode else "-",
              )
              ax.set_xlabel(custom_xlabel if custom_xlabel else x_col)
              ax.set_ylabel(custom_ylabel if custom_ylabel else y_col)
              code_str += f'df.plot(kind="line", x="{x_col}", y="{y_col}", ax=ax, marker="o", label="{plot_label}", color={"black" if bw_mode else "None"})\n'
            else:
              col = selected_columns[0]
              plot_label = legend_label if legend_label else col
              line_color = "black" if bw_mode else None
              df[col].plot(
                  kind="line",
                  ax=ax,
                  marker="o",
                  label=plot_label,
                  color=line_color,
                  linestyle="--" if bw_mode else "-",
              )
              ax.set_xlabel(
                  custom_xlabel if custom_xlabel else "インデックス"
              )
              ax.set_ylabel(custom_ylabel if custom_ylabel else col)
              code_str += f'df["{col}"].plot(kind="line", ax=ax, marker="o", label="{plot_label}", color={"black" if bw_mode else "None"})\n'

          elif graph_type == "円グラフ":
            col = selected_columns[0]
            data_series = df[col].value_counts()

            if legend_label:
              pie_labels = [l.strip() for l in legend_label.split(",")]
            else:
              pie_labels = data_series.index.tolist()

            kw = {}
            if bw_mode:
              kw = {
                  "colors": ["white"] * len(data_series),
                  "wedgeprops": {
                      "edgecolor": "black",
                      "linewidth": 1,
                  },
              }

            wedges, texts, autotexts = ax.pie(
                data_series,
                autopct="%1.1f%%",
                startangle=90,
                textprops=dict(color="black", fontsize=tick_fontsize),
                **kw,
            )

            if bw_mode:
              for i, wedge in enumerate(wedges):
                wedge.set_hatch(
                    texture_hatches[i % len(texture_hatches)]
                )

            if show_legend:
              legend = ax.legend(
                  wedges,
                  pie_labels,
                  title=custom_xlabel if custom_xlabel else col,
                  loc="center left",
                  bbox_to_anchor=(1, 0, 0.5, 1),
                  fontsize=tick_fontsize,
              )
              if legend.get_title():
                legend.get_title().set_fontsize(tick_fontsize)

              code_str += f'pie_labels = {[l.strip() for l in legend_label.split(",")] if legend_label else list(data_series.index)}\n'
              code_str += f'ax.pie(data_series, autopct="%1.1f%%", startangle=90, textprops=dict(fontsize={tick_fontsize}))\n'
              code_str += f'ax.legend(wedges, pie_labels, title="{custom_xlabel if custom_xlabel else col}", loc="center left", bbox_to_anchor=(1, 0, 0.5, 1), fontsize={tick_fontsize})\n'
            else:
              code_str += f'ax.pie(data_series, labels=pie_labels, autopct="%1.1f%%", startangle=90, textprops=dict(fontsize={tick_fontsize}))\n'

            ax.set_ylabel("")

          elif graph_type == "ヒストグラム":
            col = selected_columns[0]
            counts = df[col].value_counts().sort_index()
            if legend_label:
              custom_labels = [l.strip() for l in legend_label.split(",")]
              mapped_index = []
              for val in counts.index:
                idx = int(val) - 1
                if 0 <= idx < len(custom_labels):
                  mapped_index.append(custom_labels[idx])
                else:
                  mapped_index.append(str(val))
              counts.index = mapped_index
            else:
              custom_labels = counts.index.tolist()

            counts.plot(
                kind="bar",
                ax=ax,
                edgecolor="black",
                legend=False,
                color="white" if bw_mode else None,
            )
            if bw_mode:
              for i, bar in enumerate(ax.patches):
                bar.set_hatch(texture_hatches[i % len(texture_hatches)])

            ax.set_xlabel(custom_xlabel if custom_xlabel else col)
            ax.set_ylabel(
                custom_ylabel if custom_ylabel else "度数 (Frequency)"
            )
            plt.xticks(rotation=0)

            code_str += f'counts = df["{col}"].value_counts().sort_index()\n'
            code_str += f'counts.index = {[l.strip() for l in legend_label.split(",")] if legend_label else list(counts.index)}\n'
            code_str += 'counts.plot(kind="bar", ax=ax, edgecolor="black", legend=False, color="white" if bw_mode else None)\n'
            code_str += 'plt.xticks(rotation=0)\n'

          # 共通の編集項目の反映（フォントサイズ・タイトル・軸・目盛り・凡例）
          ax.set_title(custom_title, fontsize=title_fontsize)
          ax.tick_params(axis="both", labelsize=tick_fontsize)
          ax.xaxis.label.set_size(label_fontsize)
          ax.yaxis.label.set_size(label_fontsize)

          if enable_ylim and not (
              graph_type == "棒グラフ"
              and len(selected_columns) < 2
              or graph_type in ["円グラフ", "ヒストグラム"]
          ):
            ax.set_ylim(y_min, y_max)
            code_str += f"ax.set_ylim({y_min}, {y_max})\n"

          if show_legend and not (
              graph_type == "棒グラフ"
              and len(selected_columns) < 2
              or graph_type in ["円グラフ", "ヒストグラム"]
          ):
            legend_obj = ax.legend(fontsize=tick_fontsize)
            code_str += f"ax.legend(fontsize={tick_fontsize})\n"

          code_str += (
              f'ax.set_title("{custom_title}", fontsize={title_fontsize})\n'
          )
          code_str += f'ax.xaxis.label.set_size({label_fontsize})\n'
          code_str += f'ax.yaxis.label.set_size({label_fontsize})\n'
          code_str += (
              f'ax.tick_params(axis="both", labelsize={tick_fontsize})\n'
          )
          code_str += "plt.grid(True)\nplt.show()"

          if graph_type != "円グラフ":
            ax.grid(True, linestyle="--", alpha=0.6)

          fig.tight_layout()

          # 機能要件７：統計結果（グラフ）を表示する欄
          st.subheader("📈 統計結果（グラフ）")
          _, center_col, _ = st.columns(
              [
                  (100 - display_width_percent) / 2,
                  display_width_percent,
                  (100 - display_width_percent) / 2,
              ]
          )
          with center_col:
            st.pyplot(fig, use_container_width=True)

          # 機能要件８：実行結果のプログラムを表示する欄
          st.subheader("💻 実行したプログラムコード")
          st.code(code_str, language="python")

        except Exception as e:
          st.error(f"グラフの作成中にエラーが発生しました: {e}")

  except Exception as e:
    st.error(f"ファイルの読み込みに失敗しました: {e}")
