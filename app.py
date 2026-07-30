import streamlit as st
import pandas as pd
import altair as alt
import numpy as np
import openpyxl

# ==========================================
# 画面設定
# ==========================================
st.set_page_config(page_title="系統用蓄電池簡易収益シミュレーション", layout="wide", initial_sidebar_state="expanded")

# ==========================================
# Excelからベースケースデータを読み込み（初回のみ）
# ==========================================
@st.cache_data
def load_base_data(excel_path="simulation.xlsx"):
    """Excelのデフォルト条件（49.5kW/157kWh/東京）での計算結果を読み込み、
    スケーリング用のベースデータとして保持する"""
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws_b = wb['ベース']
    ws_d = wb['ダッシュボード']
    ws_m = wb['マスタ']
    ws_list = wb['リスト']

    # --- ベースパラメータ ---
    base = {
        'kW': ws_m.cell(row=6, column=3).value,       # 49.5
        'kWh': ws_m.cell(row=7, column=3).value,       # 157
        'DOD': ws_m.cell(row=12, column=3).value,       # 0.9
        'degradation': ws_m.cell(row=13, column=3).value, # 0.015
        'days': ws_m.cell(row=19, column=3).value,       # 355
        'commission': ws_m.cell(row=59, column=3).value,  # 0.12
        'area': '東京',
    }

    # --- ベースケース DOD容量の推移 ---
    base_dod_cap = []
    for yr in range(20):
        base_dod_cap.append(ws_b.cell(row=4, column=yr + 4).value)

    # --- ベースケース 年次データ（20年分） ---
    yearly = {'eprx': [], 'jepx_rev': [], 'jepx_cost_base': [],
              'cap_market': [], 'revenue_total': [],
              'cost_jepx': [], 'cost_takuso': [], 'cost_renew': [],
              'cost_hatsu': [], 'cost_youry': [], 'cost_nuvve': [],
              'profit': []}

    for yr in range(20):
        col_b = yr + 4   # ベースシート: D=4 が1年目
        col_d = yr + 5   # ダッシュボード: E=5 が1年目

        # ベースシートから
        eprx = sum(ws_b.cell(row=r, column=col_b).value or 0 for r in range(5, 17))
        jepx_rev = sum(ws_b.cell(row=r, column=col_b).value or 0 for r in range(17, 29))
        jepx_cost = sum(ws_b.cell(row=r, column=col_b).value or 0 for r in range(29, 41))
        cap = ws_b.cell(row=54, column=col_b).value or 0

        yearly['eprx'].append(eprx)
        yearly['jepx_rev'].append(jepx_rev)
        yearly['jepx_cost_base'].append(jepx_cost)
        yearly['cap_market'].append(cap)

        # ダッシュボードから（税込値）
        yearly['revenue_total'].append(ws_d.cell(row=48, column=col_d).value or 0)
        yearly['cost_jepx'].append(ws_d.cell(row=65, column=col_d).value or 0)
        yearly['cost_takuso'].append(ws_d.cell(row=66, column=col_d).value or 0)
        yearly['cost_renew'].append(ws_d.cell(row=67, column=col_d).value or 0)
        yearly['cost_hatsu'].append(ws_d.cell(row=68, column=col_d).value or 0)
        yearly['cost_youry'].append(ws_d.cell(row=69, column=col_d).value or 0)
        yearly['cost_nuvve'].append(ws_d.cell(row=53, column=col_d).value or 0)
        yearly['profit'].append(ws_d.cell(row=60, column=col_d).value or 0)

    # --- エリア別料金テーブル ---
    area_fees = {}
    areas_list = []
    for r in range(4, 13):
        area = ws_list.cell(row=r, column=3).value
        areas_list.append(area)
        low = ws_list.cell(row=r, column=4).value or 0
        high = ws_list.cell(row=r, column=5).value or 0
        # 発電側課金
        hatsu_base = ws_list.cell(row=r + 13, column=4).value or 0  # row 17-25
        hatsu_disc = ws_list.cell(row=r + 13, column=5).value or 0
        # 容量拠出金
        youry = ws_list.cell(row=r + 26, column=4).value or 0  # row 30-38
        # 容量市場落札価格
        cap_price = ws_list.cell(row=r + 26, column=5).value or 0

        area_fees[area] = {
            'takuso_low': low,    # 低圧 託送料金 (円/kW/月)
            'takuso_high': high,  # 高圧 託送料金
            'hatsu_base': hatsu_base,  # 発電側課金 基準単価
            'hatsu_disc': hatsu_disc,
            'youry': youry,       # 容量拠出金
            'cap_price': cap_price,  # 容量市場落札価格
        }

    # マスタの追加データ
    master_extra = {
        'takuso_jutsu': ws_m.cell(row=50, column=3).value,  # 託送従量 6.34
        'renew_unit': ws_m.cell(row=55, column=3).value,    # 再エネ賦課金 3.8
        'cap_factor': ws_m.cell(row=75, column=3).value,    # 安定電源調整係数
        'cap_type': ws_m.cell(row=79, column=3).value,      # 契約種別
        'cap_expected_kw': ws_m.cell(row=42, column=3).value,  # 容量市場向け期待容量
        'cap_income': ws_m.cell(row=43, column=3).value,    # 容量市場期待収入(千円)
    }

    wb.close()
    return base, base_dod_cap, yearly, area_fees, areas_list, master_extra


# ==========================================
# 動的シミュレーション計算エンジン
# ==========================================
def simulate(kW, kWh, area, cost_battery, cost_land, cost_epc, cost_construction,
             insurance, om_cost, warranty, repair_reserve, land_annual,
             base, base_dod_cap, yearly, area_fees, master_extra):
    """
    ベースケースデータをスケーリングして新しい条件での収益を計算する。

    スケーリングの原理:
    - EPRX収入: DOD容量に比例 → (new_dod_cap / base_dod_cap) でスケール
    - JEPX収入/調達: 同上
    - 容量市場: kW と エリア別落札価格に比例
    - 託送基本料金: kW に比例、エリアで単価変更
    - 託送従量料金: 取引量(DOD容量)に比例
    - 再エネ賦課金: 取引量に比例
    - 発電側課金: kW に比例、エリアで単価変更
    - 容量拠出金: kW に比例、エリアで単価変更
    - NUVVE手数料: 純収益の12%
    """

    base_kW = base['kW']
    base_kWh = base['kWh']
    DOD = base['DOD']
    degradation = base['degradation']
    commission = base['commission']

    # 初期費用（税込 = 税抜 * 1.1）
    total_initial_nontax = cost_battery + cost_land + cost_epc + cost_construction
    total_initial_tax = total_initial_nontax * 1.1

    # DOD容量の推移（新条件）
    new_dod_cap = []
    for yr in range(20):
        cap = kWh * DOD - kWh * DOD * degradation * yr
        new_dod_cap.append(cap)

    # エリア別料金
    fees = area_fees.get(area, area_fees['東京'])
    base_fees = area_fees['東京']

    # kW比率・DOD容量比率
    kw_ratio = kW / base_kW

    # 年次費用（保険・O&M・保証・土地維持費）千円
    equip_cost_per_year = (insurance + om_cost + warranty + land_annual) / 1000  # 円→千円
    repair_per_year = repair_reserve / 1000

    results = {
        'profits': [],
        'cum_profits': [],
        'revenues': [],
        'costs_detail': [],
    }

    for yr in range(20):
        # --- DOD容量比 ---
        if base_dod_cap[yr] > 0:
            dod_ratio = new_dod_cap[yr] / base_dod_cap[yr]
        else:
            dod_ratio = kw_ratio

        # --- 売上（税込） ---
        # EPRX + JEPX: DOD容量比でスケール
        base_market_rev = (yearly['eprx'][yr] + yearly['jepx_rev'][yr]) * 1.1
        # ベースの容量市場（税前）をkWでスケール + エリア補正
        if yearly['cap_market'][yr] > 0 and master_extra['cap_income'] > 0:
            # 容量市場 = kW比 * (新エリア落札価格/東京落札価格) * ベース容量市場収入
            cap_price_ratio = fees['cap_price'] / base_fees['cap_price'] if base_fees['cap_price'] > 0 else 1
            new_cap = yearly['cap_market'][yr] * kw_ratio * cap_price_ratio
        else:
            new_cap = 0

        # EPRX増加割合（C87=1）はベースと同じ
        market_rev_scaled = (yearly['eprx'][yr] * dod_ratio + yearly['jepx_rev'][yr] * dod_ratio) * 1.1
        cap_rev_scaled = new_cap * 1.1
        total_revenue = market_rev_scaled + cap_rev_scaled

        # --- 費用（税込） ---
        # JEPX調達費用: DOD容量比でスケール
        cost_jepx = yearly['jepx_cost_base'][yr] * dod_ratio * 1.1

        # 託送料金: 基本(kW比×エリア単価比) + 従量(DOD容量比)
        takuso_basic_ratio = (fees['takuso_low'] / base_fees['takuso_low']) if base_fees['takuso_low'] > 0 else 1
        cost_takuso = yearly['cost_takuso'][yr] * kw_ratio * takuso_basic_ratio
        # 従量部分の補正（簡略化：託送費用に含まれている）

        # 再エネ賦課金: DOD容量比
        cost_renew = yearly['cost_renew'][yr] * dod_ratio

        # 発電側課金: kW比 × エリア単価比
        hatsu_ratio = fees['hatsu_base'] / base_fees['hatsu_base'] if base_fees['hatsu_base'] > 0 else 1
        cost_hatsu = yearly['cost_hatsu'][yr] * kw_ratio * hatsu_ratio

        # 容量拠出金: kW比 × エリア単価比
        youry_ratio = fees['youry'] / base_fees['youry'] if base_fees['youry'] > 0 else 1
        cost_youry = yearly['cost_youry'][yr] * kw_ratio * youry_ratio

        # 市場取引費用合計
        market_costs = cost_jepx + cost_takuso + cost_renew + cost_hatsu + cost_youry

        # NUVVE手数料: (売上 - 市場取引費用) × 12%
        cost_nuvve = (total_revenue - market_costs) * commission

        # 設備維持費用（税込）
        cost_equip = equip_cost_per_year * 1.1
        cost_repair = repair_per_year * 1.1

        # --- 利益 ---
        total_cost = market_costs + cost_nuvve + cost_equip + cost_repair
        profit = total_revenue - total_cost

        results['profits'].append(profit)
        results['revenues'].append(total_revenue)
        results['costs_detail'].append({
            'market_costs': market_costs,
            'nuvve': cost_nuvve,
            'equip': cost_equip,
            'repair': cost_repair,
        })

    # 累計利益
    cum = 0
    for p in results['profits']:
        cum += p
        results['cum_profits'].append(cum)

    # --- IRR計算 ---
    initial_cf = -total_initial_tax / 1000  # 千円単位
    cashflows = [initial_cf] + results['profits']

    def calc_irr(cfs):
        try:
            return float(np.irr(cfs)) if hasattr(np, 'irr') else float(np_irr(cfs))
        except:
            return None

    def np_irr(values):
        """numpy_financial互換のIRR計算"""
        values = np.array(values, dtype=float)
        # Newton法
        rate = 0.1
        for _ in range(100):
            npv = sum(v / (1 + rate) ** i for i, v in enumerate(values))
            dnpv = sum(-i * v / (1 + rate) ** (i + 1) for i, v in enumerate(values))
            if abs(dnpv) < 1e-12:
                break
            rate -= npv / dnpv
            if abs(npv) < 1e-10:
                break
        return rate

    pirr_5 = np_irr(cashflows[:6]) * 100 if len(cashflows) >= 6 else None
    pirr_10 = np_irr(cashflows[:11]) * 100 if len(cashflows) >= 11 else None
    pirr_15 = np_irr(cashflows[:16]) * 100 if len(cashflows) >= 16 else None
    pirr_20 = np_irr(cashflows[:21]) * 100 if len(cashflows) >= 21 else None

    # --- 投資回収期間 ---
    initial_cost_k = total_initial_tax / 1000  # 千円
    cum_for_payback = []
    c = -initial_cost_k
    for p in results['profits']:
        c += p
        cum_for_payback.append(c)

    # Excelの計算ロジックを再現:
    # 追加月数 = ROUNDUP(残額 / (翌年利益 / 12), 0)  ← 切り上げ
    # 修正総月数 = ((回収年 - 開始年) * 12 + (追加月数 - 開始月)) + 1
    start_year = 2027
    start_month = 1
    payback_str = "20年以上"
    for i, c in enumerate(cum_for_payback):
        if c >= 0:
            recovery_year = start_year + i  # 回収が完了する暦年
            if i == 0:
                extra_months = int(np.ceil(initial_cost_k / (results['profits'][0] / 12)))
            else:
                prev_cum = cum_for_payback[i - 1]
                extra_months = int(np.ceil(abs(prev_cum) / (results['profits'][i] / 12)))
            total_months = ((recovery_year - start_year) * 12 + (extra_months - start_month)) + 1
            years = total_months // 12
            rem_months = total_months % 12
            if rem_months == 12:
                years += 1
                rem_months = 0
            payback_str = f"{years}年{rem_months}ヶ月"
            break

    results['pirr_5'] = pirr_5
    results['pirr_10'] = pirr_10
    results['pirr_15'] = pirr_15
    results['pirr_20'] = pirr_20
    results['payback'] = payback_str
    results['total_initial'] = total_initial_nontax
    results['total_initial_tax'] = total_initial_tax

    return results


# ==========================================
# CSSスタイリング
# ==========================================
st.markdown("""
<style>
    .stApp {
        background-color: #F9FAFB;
    }
    [data-testid="stSidebar"] {
        background-color: #FFFFFF !important;
        border-right: 1px solid #E5E7EB !important;
    }
    .title-band {
        background-color: transparent;
        color: #111827;
        padding: 0px 0px 12px 0px;
        font-size: 26px;
        font-weight: 800;
        border-bottom: 2px solid #E5E7EB;
        margin-bottom: 32px;
        letter-spacing: -0.5px;
    }
    .kpi-wrapper {
        display: flex;
        gap: 16px;
        margin-bottom: 32px;
    }
    .kpi-box {
        flex: 1;
        background-color: #FFFFFF;
        border: 1px solid #E5E7EB;
        border-top: 4px solid #059669;
        border-radius: 8px;
        padding: 20px 16px;
        box-shadow: 0 1px 3px rgba(0,0,0,0.05);
    }
    .kpi-label {
        font-size: 12px;
        color: #6B7280;
        font-weight: 600;
        margin-bottom: 8px;
        text-transform: uppercase;
        letter-spacing: 0.5px;
    }
    .kpi-value {
        font-size: 24px;
        font-weight: 700;
        color: #111827;
    }
    thead tr th {
        background-color: #F3F4F6 !important;
        color: #374151 !important;
        font-weight: 600 !important;
        border-bottom: none !important;
    }
    h3, h4 {
        color: #111827 !important;
        font-weight: 700 !important;
        font-size: 18px !important;
        margin-bottom: 16px !important;
    }
</style>
""", unsafe_allow_html=True)

# ==========================================
# データ読み込み
# ==========================================
try:
    base, base_dod_cap, yearly, area_fees, areas_list, master_extra = load_base_data()
    data_loaded = True
except Exception as e:
    data_loaded = False
    error_message = str(e)

# ==========================================
# サイドバー：条件設定
# ==========================================
st.sidebar.markdown("<h3 style='margin-top:0;'>条件設定</h3>", unsafe_allow_html=True)

selected_area = st.sidebar.selectbox("エリア", areas_list if data_loaded else ["東京"], index=2)

st.sidebar.markdown("#### システム仕様")
col1, col2 = st.sidebar.columns(2)
with col1:
    output_kw = st.sidebar.number_input("出力 (kW)", min_value=0.0, value=49.5, step=1.0)
with col2:
    capacity_kwh = st.sidebar.number_input("容量 (kWh)", min_value=0.0, value=157.0, step=1.0)

st.sidebar.markdown("#### 初期費用（税抜・円）")
cost_battery = st.sidebar.number_input("蓄電池設備代", min_value=0, value=16800000, step=100000)
cost_land = st.sidebar.number_input("土地代", min_value=0, value=1000000, step=100000)
cost_epc = st.sidebar.number_input("EPC工事代", min_value=0, value=1000000, step=100000)
cost_construction = st.sidebar.number_input("工事費負担金", min_value=0, value=500000, step=100000)

total_initial_cost = cost_battery + cost_land + cost_epc + cost_construction
st.sidebar.info(f"初期費用合計: {total_initial_cost:,.0f} 円")

st.sidebar.markdown("#### ランニングコスト（税抜・円/年）")
insurance = st.sidebar.number_input("保険", min_value=0, value=0, step=10000)
om_cost = st.sidebar.number_input("O&M費用", min_value=0, value=0, step=10000)
warranty = st.sidebar.number_input("メーカー保証", min_value=0, value=0, step=10000)
repair_reserve = st.sidebar.number_input("修繕積立金", min_value=0, value=0, step=10000)
land_annual = st.sidebar.number_input("土地（固定資産税・賃借料）", min_value=0, value=0, step=10000)

simulate_button = st.sidebar.button("シミュレーション実行", type="primary", width="stretch")

# ==========================================
# メイン画面
# ==========================================
if simulate_button:
    if not data_loaded:
        st.error(f"Excelファイルの読み込みに失敗しました。\n詳細: {error_message}")
    elif output_kw <= 0 or capacity_kwh <= 0:
        st.error("出力・容量は0より大きい値を入力してください。")
    else:
        # シミュレーション実行
        results = simulate(
            kW=output_kw, kWh=capacity_kwh, area=selected_area,
            cost_battery=cost_battery, cost_land=cost_land,
            cost_epc=cost_epc, cost_construction=cost_construction,
            insurance=insurance, om_cost=om_cost, warranty=warranty,
            repair_reserve=repair_reserve, land_annual=land_annual,
            base=base, base_dod_cap=base_dod_cap, yearly=yearly,
            area_fees=area_fees, master_extra=master_extra
        )

        # --- タイトル ---
        st.markdown('<div class="title-band">系統用蓄電池簡易収益シミュレーション</div>', unsafe_allow_html=True)

        # --- KPI ---
        pirr5_str = f"{results['pirr_5']:.2f}%" if results['pirr_5'] is not None else "N/A"
        pirr10_str = f"{results['pirr_10']:.2f}%" if results['pirr_10'] is not None else "N/A"
        pirr15_str = f"{results['pirr_15']:.2f}%" if results['pirr_15'] is not None else "N/A"
        pirr20_str = f"{results['pirr_20']:.2f}%" if results['pirr_20'] is not None else "N/A"

        st.markdown(f"""
        <div class="kpi-wrapper">
            <div class="kpi-box"><div class="kpi-label">投資回収期間</div><div class="kpi-value">{results['payback']}</div></div>
            <div class="kpi-box"><div class="kpi-label">P-IRR (5年)</div><div class="kpi-value">{pirr5_str}</div></div>
            <div class="kpi-box"><div class="kpi-label">P-IRR (10年)</div><div class="kpi-value">{pirr10_str}</div></div>
            <div class="kpi-box"><div class="kpi-label">P-IRR (15年)</div><div class="kpi-value">{pirr15_str}</div></div>
            <div class="kpi-box"><div class="kpi-label">P-IRR (20年)</div><div class="kpi-value">{pirr20_str}</div></div>
        </div>
        """, unsafe_allow_html=True)

        # --- 収益推移テーブル ---
        st.markdown("### 収益推移 (千円)")
        display_years = [1, 2, 3, 4, 5, 10, 15, 20]
        table_data = {
            "年数": [str(y) for y in display_years],
            "利益額": [f"{results['profits'][y-1]:,.0f}" for y in display_years],
            "累計利益額": [f"{results['cum_profits'][y-1]:,.0f}" for y in display_years],
        }
        df_top = pd.DataFrame(table_data).set_index("年数").T
        st.dataframe(df_top, width="stretch")

        st.markdown("<br>", unsafe_allow_html=True)

        # --- グラフ ---
        st.markdown("### 年次利益額の推移 (千円)")
        df_bar = pd.DataFrame({
            "年数": list(range(1, 21)),
            "利益額": results['profits']
        })

        chart = alt.Chart(df_bar).mark_bar(
            color="#059669", cornerRadiusTopLeft=4, cornerRadiusTopRight=4
        ).encode(
            x=alt.X('年数:O', title='年数', axis=alt.Axis(labelAngle=0, grid=False, domainOpacity=0)),
            y=alt.Y('利益額:Q', title='', axis=alt.Axis(grid=True, gridColor="#E5E7EB", domainOpacity=0)),
            tooltip=['年数', '利益額']
        ).properties(height=320)

        st.altair_chart(chart, use_container_width=True)

        st.markdown("<br>", unsafe_allow_html=True)

        # --- サマリー（2カラム） ---
        col_left, col_right = st.columns(2)

        with col_left:
            st.markdown("#### プロジェクト概要")
            contract_type = "低圧" if output_kw < 50 else ("高圧" if output_kw < 2000 else "特別高圧")
            overview_data = {
                "項目": ["初期費用(税抜)", "入札市場", "連系時期", "運用期間", "エリア", "出力・容量", "契約種別"],
                "内容": [
                    f"{total_initial_cost:,.0f}円",
                    "卸電力市場(JEPX)・需給調整市場(EPRX)・容量市場",
                    "2027年1月（運用開始：2027年2月）",
                    "20年間",
                    f"{selected_area}電力エリア",
                    f"出力：{output_kw}kW 容量：{capacity_kwh}kWh",
                    contract_type
                ]
            }
            st.table(pd.DataFrame(overview_data).set_index("項目"))

        with col_right:
            st.markdown("#### アグリゲーションご提案内容")
            agg_data = {
                "項目": ["初期導入費用", "運用管理費", "従量運用報酬シェア率"],
                "内容": ["0円", "0円", "12%"]
            }
            st.table(pd.DataFrame(agg_data).set_index("項目"))

        # --- 注釈 ---
        st.caption("※運用開始してから最初の5ヶ月間はJEPXでアービトラージ取引を行う。")
        st.caption("※経済産業省の需給調整市場ガイドラインの範囲内での入札を行う。")
        st.caption("※試算結果は税込金額。")
        st.caption("※条件変更時の収益はベースケースからのスケーリングによる近似計算です。")

else:
    st.info("左側のサイドバーで条件を設定し、「シミュレーション実行」ボタンを押してください。")
