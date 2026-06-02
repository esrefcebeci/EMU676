"""
=============================================================================
ASELSAN Rolling Horizon Ortak Sipariş Algoritması (Online JRP)
- Yaşa Bağlı Gecikme Cezası (Age-Dependent Backorder Penalty) Entegreli
- MALİYET MİNİMİZASYONU (Cost-Minimizing What-If Simülasyonu) Yaklaşımı
- Tüm Ufuklar İçin Maliyet Kırılımlı Analiz
=============================================================================
"""

import openpyxl
import math
import os
from copy import deepcopy

# =============================================================================
# GLOBAL SABİTLER
# =============================================================================
# Karşılanamayan bir ürünün 1 aylık gecikme cezası (Stok tutma maliyetinin katı)
PENALTY_MULTIPLIER = 5.0

# =============================================================================
# BÖLÜM 1: VERİ OKUMA FONKSİYONU
# =============================================================================
def load_data(filepath: str) -> dict:
    wb = openpyxl.load_workbook(filepath, read_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))

    seen_p, seen_s = set(), []
    products, sectors = [], []
    for r in rows[1:]:
        p, s = r[0], r[1]
        if isinstance(p, int) and p not in seen_p:
            seen_p.add(p)
            products.append(p)
        if isinstance(s, str) and s not in seen_s:
            seen_s.append(s)
            sectors.append(s)
    products.sort()

    T = 12

    block_edges = [0, 10, 20, 30, 40, 50, 60, 70, 80, 90, 100]
    block_min = {p: block_edges[:-1] for p in products}
    block_max = {p: block_edges[1:] for p in products}

    block_cost, h, LT = {}, {}, {}
    n = len(products)
    for i in range(2, 2 + n):
        r = rows[i]
        urun = int(r[18])
        block_cost[urun] = [round(r[19 + j], 4) for j in range(10)]
        h[int(r[30])] = float(r[31])
        try:
            LT[int(r[33])] = int(r[34])
        except (TypeError, IndexError):
            LT[urun] = 1

    demand = {p: {t: 0 for t in range(1, T+1)} for p in products}
    for r in rows[1:]:
        p = r[0]
        if not isinstance(p, int): continue
        for t in range(1, T+1):
            val = r[t + 4] or 0
            demand[p][t] += val

    return {
        'products'      : products,
        'T'             : T,
        'block_min'     : block_min,
        'block_max'     : block_max,
        'block_cost'    : block_cost,
        'h'             : h,
        'LT'            : LT,
        'demand'        : demand,
    }

# =============================================================================
# BÖLÜM 2: YARDIMCI FONKSİYONLAR
# =============================================================================
def find_block(quantity: float, block_min: list, block_max: list) -> int:
    for k, (lo, hi) in enumerate(zip(block_min, block_max)):
        if lo < quantity <= hi: return k
    if quantity <= block_min[0]: return len(block_min) - 1
    return len(block_min) - 1

def best_block_for_quantity(quantity: float, block_cost: list, block_min: list, block_max: list) -> tuple:
    k = find_block(quantity, block_min, block_max)
    return k, block_cost[k]

# =============================================================================
# BÖLÜM 3: ROLLING HORIZON - MALİYET MİNİMİZASYONU ALGORİTMASI
# =============================================================================
def rolling_horizon_backorder(data: dict, horizon: int) -> dict:
    products   = data['products']
    T          = data['T']
    block_min  = data['block_min']
    block_max  = data['block_max']
    block_cost = data['block_cost']
    h          = data['h']
    LT         = data['LT']
    demand     = data['demand']

    inventory   = {p: 0.0 for p in products}
    order_queue = {p: []  for p in products}
    backorders  = {p: [] for p in products}

    total_order    = 0.0
    total_holding  = 0.0
    total_penalty  = 0.0

    for t in range(1, T + 1):
        for p in products:
            bmin, bmax, bcst = block_min[p], block_max[p], block_cost[p]
            hp, lp = h[p], LT[p]
            base_penalty = hp * PENALTY_MULTIPLIER

            # ── GERÇEK DÜNYA: 1. Teslimatları Al ──────────────────────────────
            arrived = sum(qty for (arr_t, qty) in order_queue[p] if arr_t == t)
            order_queue[p] = [(arr_t, qty) for (arr_t, qty) in order_queue[p] if arr_t != t]

            while arrived > 0 and backorders[p]:
                oldest = backorders[p][0]
                if arrived >= oldest['amount']:
                    arrived -= oldest['amount']
                    backorders[p].pop(0)
                else:
                    oldest['amount'] -= arrived
                    arrived = 0

            inventory[p] += arrived

            # ── GERÇEK DÜNYA: 2. Talebi Karşıla / Cezaya Yaz ──────────────────
            d_pt = demand[p][t]
            if inventory[p] >= d_pt:
                inventory[p] -= d_pt
            else:
                unmet_demand = d_pt - inventory[p]
                inventory[p] = 0.0
                if unmet_demand > 0:
                    backorders[p].append({'amount': unmet_demand, 'age': 0})

            # ── GERÇEK DÜNYA: 3. Maliyetleri Hesapla ──────────────────────────
            holding_cost_pt = hp * inventory[p]
            penalty_cost_pt = 0.0
            total_backlog_qty = 0.0

            for b_item in backorders[p]:
                b_item['age'] += 1
                penalty_cost_pt += b_item['amount'] * b_item['age'] * base_penalty
                total_backlog_qty += b_item['amount']

            total_holding += holding_cost_pt
            total_penalty += penalty_cost_pt


            # ── ADIM 4: EKONOMİK UFUK OPTİMİZASYONU (Mini-Simülatör) ──────────
            # Bu ufuk (horizon) içinde kapatılması gereken net bir açık var mı?
            window_end = min(t + horizon, T)
            future_demand = sum(demand[p].get(tt, 0) for tt in range(t + 1, window_end + 1))
            total_need = total_backlog_qty + future_demand
            stock_avail = inventory[p] + sum(qty for (arr_t, qty) in order_queue[p])
            net_need = max(total_need - stock_avail, 0.0)

            if net_need > 0:
                # Fırsat İndirimi Hesapla: Ufuktaki TÜM ihtiyacı tek kalemde alırsak kaça gelir?
                k_star, unit_cost = best_block_for_quantity(net_need, bcst, bmin, bmax)
                sim_order_cost = bcst[k_star] * net_need

                best_sim_cost = float('inf') # En ucuz senaryoyu bulmak için referans
                best_delay_month = 0         # Siparişi kaç ay sonra vereceğimiz

                max_delay = window_end - t   # Maksimum bekleyebileceğimiz süre (Ufkun sonu)

                # Senaryoları test et: "Siparişi bugün versem (0)", "1 ay sonra versem (1)" ...
                for delay in range(max_delay + 1):

                    # ── İÇ SİMÜLASYON BAŞLIYOR (Geleceği Kopya Üzerinde Yaşa) ──
                    sim_inv = inventory[p]
                    sim_backorders = deepcopy(backorders[p])
                    sim_order_queue = deepcopy(order_queue[p])

                    # Test Edilen Senaryo: Siparişi "delay" ay sonra ver.
                    sim_delivery_t = t + delay + lp
                    sim_order_queue.append((sim_delivery_t, net_need))

                    # Bu senaryonun faturası (Şimdilik sadece sipariş maliyeti var)
                    sim_total_cost = sim_order_cost

                    # Siparişin gelip borçları kapatmasını görmek için simülasyonu uzat
                    sim_end = window_end + lp

                    # Gelecek ayları gün gün simüle et
                    for i in range(t + 1, sim_end + 1):

                        # Simüle edilmiş teslimatlar
                        arr = sum(q for (dt, q) in sim_order_queue if dt == i)
                        sim_order_queue = [(dt, q) for (dt, q) in sim_order_queue if dt != i]

                        while arr > 0 and sim_backorders:
                            oldest = sim_backorders[0]
                            if arr >= oldest['amount']:
                                arr -= oldest['amount']
                                sim_backorders.pop(0)
                            else:
                                oldest['amount'] -= arr
                                arr = 0
                        sim_inv += arr

                        # Simüle edilmiş talepler
                        d_i = demand[p].get(i, 0)
                        if sim_inv >= d_i:
                            sim_inv -= d_i
                        else:
                            unmet = d_i - sim_inv
                            sim_inv = 0.0
                            sim_backorders.append({'amount': unmet, 'age': 0})

                        # Simüle edilmiş maliyetler (Stok + Ceza)
                        sim_total_cost += hp * sim_inv
                        for b_item in sim_backorders:
                            b_item['age'] += 1
                            sim_total_cost += b_item['amount'] * b_item['age'] * base_penalty

                    # ── İÇ SİMÜLASYON BİTTİ ──

                    # Eğer bu gecikme senaryosunun faturası, şu ana kadar bulduğumuz en ucuzuysa kaydet
                    if sim_total_cost < best_sim_cost:
                        best_sim_cost = sim_total_cost
                        best_delay_month = delay

                # KARAR ANI: Test edilen tüm alternatifler içinde en ucuz maliyet
                # siparişi "BUGÜN (delay=0)" vermekse siparişi tetikle!
                if best_delay_month == 0:
                    total_order += sim_order_cost
                    delivery_t = t + lp
                    order_queue[p].append((delivery_t, net_need))

    total_cost = total_order + total_holding + total_penalty

    return {
        'total_cost'   : total_cost,
        'order_cost'   : total_order,
        'holding_cost' : total_holding,
        'penalty_cost' : total_penalty
    }

# =============================================================================
# BÖLÜM 4: TOPLU ÇALIŞTIRMA VE GÖRÜŞ UFKU (LOOKAHEAD) ANALİZİ
# =============================================================================
if __name__ == "__main__":

    ANA_DIZIN = "."

    max_T = 12
    test_horizons = list(range(max_T + 1))  # 0'dan 12'ye kadar ufukları dener

    summary_wb = openpyxl.Workbook()
    summary_ws = summary_wb.active
    summary_ws.title = "Maliyet_Minimizasyonlu_Analiz"

    headers = ["Klasör Adı", "Dosya Adı"]
    for hz in test_horizons:
        headers.extend([
            f"Hz={hz}_Toplam",
            f"Hz={hz}_Siparis",
            f"Hz={hz}_Stok",
            f"Hz={hz}_Ceza"
        ])
    summary_ws.append(headers)

    print("=" * 90)
    print(" ASELSAN RH - Maliyet Minimizasyonu (What-If) Analizi Başlatılıyor...")
    print("=" * 90)

    basarili_sayisi = 0
    hata_sayisi = 0

    for kok_dizin, klasorler, dosyalar in os.walk(ANA_DIZIN):
        for dosya_adi in dosyalar:
            if dosya_adi.endswith(".xlsx") and not dosya_adi.startswith("~$"):

                if dosya_adi == "Ufuk_Analizi_Ekonomik_Sonuclar.xlsx":
                    continue

                dosya_tam_yolu = os.path.join(kok_dizin, dosya_adi)
                klasor_adi = os.path.basename(kok_dizin)

                print(f"\n[İŞLENİYOR] {klasor_adi} / {dosya_adi}")

                try:
                    data = load_data(dosya_tam_yolu)
                    row_data = [klasor_adi, dosya_adi]

                    for hz in test_horizons:
                        res = rolling_horizon_backorder(data, horizon=hz)
                        row_data.extend([
                            round(res['total_cost'], 2),
                            round(res['order_cost'], 2),
                            round(res['holding_cost'], 2),
                            round(res['penalty_cost'], 2)
                        ])

                    summary_ws.append(row_data)
                    basarili_sayisi += 1
                    print("  -> Başarıyla simüle edildi ve kaydedildi.")

                except Exception as e:
                    hata_sayisi += 1
                    print(f"  -> [HATA] Dosya işlenemedi: {e}")
                    error_row = [klasor_adi, dosya_adi] + [f"Hata: {str(e)}"] * (len(test_horizons) * 4)
                    summary_ws.append(error_row)

    cikti_dosyasi = "Ufuk_Analizi_Ekonomik_Sonuclar.xlsx"
    summary_wb.save(cikti_dosyasi)

    print("\n" + "=" * 90)
    print("İŞLEM TAMAMLANDI!")
    print(f"Toplam Başarılı: {basarili_sayisi} | Hatalı: {hata_sayisi}")
    print(f"Tüm maliyet kırılımları '{cikti_dosyasi}' adlı dosyaya kaydedilmiştir.")
    print("=" * 90)