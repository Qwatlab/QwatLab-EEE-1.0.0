QwatLab: EV Environment & Economy (TTW) v1.1.4
Please read the license and usage requirements before using the software.
Dasturdan foydalanishdan avval litsenziya va dasturdan foydalanish talablarini o'qib chiqing.

🇺🇿 Oʻzbek tilidagi tavsif
QwatLab: EV Environment & Economy (TTW) v1.1.4 — shahar va shahar atrofi jamoat transporti koridorlarida elektr avtobuslar (E-Bus) hamda ichki yonuv dvigatelli transport vositalarini 
(Chevrolet Damas II CNG/benzin, 12 m Dizel Euro-5/6, 12 m CNG Euro-5/6) qat'iy Tank-to-Wheel (TTW) chegarasida energetik, ekologik va ekspluatatsion jihatdan qiyosiy 
modellashtirish uchun yaratilgan Python dasturiy platformasi. U QwatLab raqamli egizak (Digital Twin) ekotizimidagi 5-dastur bo'lib 
(EGAD (DGU 69148) -> DCMG (DGU 63675) -> MADE -> SDL (v1.1.4 / v2.0.0) -> ENV-ECN (TTW) v1.1.4), O'zbekiston OAK 05.05.01 ("Energetika tizimlari va majmualari") moslashtirilgan.

Dasturiy platforma tavsifi
Ushbu platforma 4 faslli dala kuzatuvlari (36 ta 10 daqiqalik sanoq), 2026-yil O'zbekiston rasmiy taqvimi (PF-257 bayramlari va OTM qishki ta'tili), 12 oylik benzin/metan 
jadvali hamda Universal SDL (v1.1.4 va v2.0.0+) batareya degradatsiyasi ko'prigini yagona stoxastik muhitda birlashtiradi. Dastur Streamlit freymvorki asosida 5 menyuli 
qulflanadigan ish oqimi (Workflow Lock Gates) va headless --self-test avtomatik tekshiruv rejimida ishlaydi. Barcha hisob-kitoblar Common Random Numbers (CRN) va Latin Hypercube 
Sampling (LHS) usullariga tayangan Monte-Karlo dvigatelida bajarilib, natijalar P5-P50-P95 ishonch oraliqlari bilan XLSX, CSV, JSON, TXT va ZIP formatlarida eksport qilinadi.
Asosiy hisoblash va tahlil yo‘nalishlari
* Empirik ma'lumotlar, 2026-yil taqvimi va yoqilg'i jadvali: Tayyor to'ldirilgan namuna Excel (.xlsx) faylini yuklab olish va qayta import qilish, 4 fasl x 3 vaqt oynasi bo'yicha 
36 ta kuzatuvni qayta ishlash, 2026-yil rasmiy taqvim koeffitsiyenti (k_cal) va 12 oylik Damas II benzin/metan taqsimotini 0.5-20.0 yillik kabisa yilli (2028, 2032) oylik davrda 
modellashtirish.
* Universal SDL integratsiya ko'prigi (v1.1.4 va v2.0.0+): QwatLab_SDL_v*_Master_Data.xlsx, CSV+JSON, .zip arxivi yoki lokal papkadan R1-R5 zaryadlash rejimlari bo'yicha haqiqiy 
SOH_pack(t) va R0_Growth_Factor(t) egri chiziqlarini avtomatik o'qish, 2_Seasonal_Trip_KPIs dan fizik alpha_R0 ulushini chiqarish, batareya sig'imi (C_nom), DoD, 
AC/DC zaryad f.i.k. va fasllik Wh/km ni sinxronlash (SDL ulanmaganda 100% avtonom rejimda ishlash).
* TTW energiya balansi va 05.05.01 yagona energetik ko'rsatkichlar: Damas II, 12 m Dizel, 12 m CNG va 12 m LFP Elektrobus uchun fasllik ICE HVAC simmetriyasi (avtobuslarda yozgi 
konditsioner/qishki isitish, Damas II da yoz=1.00x va qishki sovuq start), yo'lovchi massasining tortish energiyasiga tuzatmasi (+4%/t), ikki bosqichli LFP degradatsiya 
(beta_R1/beta_R2 yoki SOH < 80% da almashtirish) hamda 05.05.01 uchun 7 ta yagona energetik mezon (Wh/pkm, Wh/km, pkm/kWh_TTW, kWh_TTW/100 pax-trip, o'rtacha uzluksiz 
quvvat MW, g CO2/kWh_TTW, mg PM2.5/kWh_TTW, nisbiy energiya nisbati k_E).
* Stexiometrik emissiya va havo sifati balansi: IPCC (2019) bo'yicha 0.00% xatolikdagi stexiometrik CO2 massa balansi (2.008 kg/m3 CNG, 2.231 kg/L benzin, 2.660 kg/L dizel), 
EMEP/EEA (2023/2026) bo'yicha egzoz (NOx, CO, PM2.5, benzol C6H6) hamda no-egzoz (tormoz va shina-yo'l PM2.5, shina mikroplastigi TSP, regenerativ tormozlash RBI 
qisqartirishi) chiqindilari va kritik tarmoq uglerod intensivligi (CI_BE).
* Tranzit ekspluatatsiyasi va depo infratuzilmasi: Koridor kesimidan mustaqil bir yo'nalishli PPHPD (50/50), taqvimiy va ish kuni pik intervallari (Headway), yo'l bandligi 
(PCU-km), foydali batareya sig'imi (E_usable), sutkalik va yozgi pik zaryadlash sikllari (n_chg), 1-24 soat/kun smena rejimlari hamda alohida ajratilgan tungi 1-to-1 
(Depot_Peak_MW_1to1, 80 kW) va umumiy tezkor (Depot_Peak_MW_Shared, 150 kW) depo pik quvvatlari.
* Stoxastik sezgirlik, vizualizatsiya va eksport: CRN + LHS Monte-Karlo (N = 2,000 - 20,000), yagona bazali OAT Tornado sezgirlik tahlili, Global Spearman GSA (rho va R^2 %), 
tenglashish bandligi (O_BE), interaktiv Plotly grafiklari, formatlangan ko'p varaqli Excel (.xlsx), Plotter_Ready_Data.json, Summary_Report.txt, Execution_Audit_Log.txt va 
kanonik .zip arxiv eksporti.

Dasturiy arxitekturaning rivojlanishi va modullashtirish rejasi
QwatLab: EV ENV-ECN platformasining keyingi avlod v2.0.0 (Universal Ekologik, Texnik-Iqtisodiy [TEA] va Komponent-Takomillashtirish [A/B Delta] Prognozlash Platformasi) 
versiyasiga o'tish bo'yicha rivojlanish yo'l xaritasi 3 ta asosiy bosqichda rejalashtirilgan:

1-bosqich. Modullarga bo'lish (src/-layout) va GUI ni hisoblash yadrosidan to'liq ajratish (v2.0.0):
Yagona faylli Streamlit prototipidan 100% izolyatsiya qilingan, CLI, pytest va Python API orqali to'g'ridan-to'g'ri chaqiriladigan 11 ta mustaqil hisoblash/eksport moduli va PySide6 
(Qt6) interfeys qatlamiga o'tish:
1. core/ (schema + store) – Pydantic v2 sxemalari, 3 ta tahlil rejimi konfiguratsiyasi, kaskadli invalidatsiya, UZS/USD/EUR birliklari va Execution_Audit_Log.
2. io/ecosystem_bridge.py – Universal SDL (v1.1.4/v2.0.0+), MADE va dala Excel parseri, R1-R5 hamda juftlangan A/B fayllarni yuklash ko'prigi.
3. physics/component_delta.py – EV ning 1 yoki bir nechta qismini takomillashtirishda massa-energiya-degradatsiya kaskadini hisoblovchi A/B Delta dvigateli.
4. physics/universal_vehicle.py – 20 kg dan 40 000 kg gacha bo'lgan barcha transport sinflari (BEV, PHEV, HEV, Benzin, LPG, CNG, Dizel) uchun mavsumiy HVAC, SOH/R0 va TTW energiya modeli.
5. physics/fleet_depot.py – Yakka (vkm), yo'lovchi (pkm) va yuk (tkm) rejimlari, 2026-2046 kabisa taqvimi, 50/50 PPHPD, Headway va 1-to-1 vs Shared depo MW hisoblagichi.
6. physics/emissions_ipcc.py – Stexiometrik 0.00% IPCC CO2, NOx/PM2.5/CO/Benzol, ICE eskirishi, RBI, CI_BE va O_BE moduli.
7. economics/tco_upgrade.py – CAPEX, EOL batareya almashtirish (learning curve), TOU + Demand Charge, M&R, qoldiq/second-life BESS qiymati va Komponent Upgrade-ROI moduli.
8. economics/capital_finance.py – 1-20 yillik Cash Flow, FNPV, FIRR/MIRR, SPP/DPP, BCR, LCOP/LCOM/LCOT, kredit/lizing annuiteti, Fisher real diskont va valyuta stressi.
9. economics/externalities_mac.py – MAC (USD/t CO2), ijtimoiy uglerod qiymati (SCC), uglerod kreditlari, sog'liqni saqlash tashqi zararlari, PCU/VoTT tirbandlik tejalishi, ijtimoiy ENPV 
va EBCR.
10. analytics/monte_carlo_forecast.py – Yagona CRN + LHS (N_MC <= 20,000), 1-20 yillik stoxastik prognoz, P(NPV > 0), VaR_95/CVaR_95, OAT Tornado, Spearman GSA va 2D Break-Even xaritalari.
11. io/export_hub.py – Plotter v1.1.4 kanonik ZIP/JSON, 20 yillik formulali TEA_Executive_Workbook.xlsx, LaTeX .tex (booktabs) va Word .docx hisobotlari hamda SHA-256 manifesti.
12. ui/ – PySide6 (Qt6) asosidagi 9 menyuli desktop interfeys, asinxron QThread workerlar va jonli Matplotlib grafiklari.

2-bosqich. Uchta universal tahlil rejimi va EV Komponent-Delta (A/B) kaskad dvigatelini ishlab chiqish:
Tizimni bitta avtobus koridoridan 20 kg dan 40 000 kg gacha bo'lgan 5 ta universal transport sinfiga (yengil skuter/mototsikl, sedan/taksi, tijorat LCV/Damas, 8-18 m avtobuslar, 
5-40 t yuk/karyer EV) kengaytirish hamda 3 ta bog'langan rejimni joriy etish: Rejim A (Universal EV vs ICE/HEV/PHEV), Rejim B (EV ning 8 ta asosiy tugunidan — batareya kimyosi, faol 
BMS, BTMS/issiqlik nasosi, SiC invertor, dvigatel/reduktor, regenerativ tormoz, aerodinamika/kuzov/shina, zaryadlagich — birini takomillashtirishda EV_Baseline vs EV_Upgraded kaskadli 
farqi, NPV_comp, DPP_comp va maksimal maqbul narx C_comp,max prognozi) va Rejim C (Koridor, Flot, Taqvim va Depo infratuzilmasi).

3-bosqich. To'liq Texnik-Iqtisodiy (TEA) sintez, PySide6 (Qt6) 9-menyuli interfeys va .exe tarqatish:
Operator (TCO), Investor/Bank (FNPV/FIRR/DPP) va Davlat/Jamiyat (MAC/SCC/ENPV) iqtisodiy darajalarini to'liq birlashtirish, 9 menyuli kaskadli xavfsizlik qoidalariga ega PySide6 (Qt6) 
desktop ilovasini qurish, fizik, komponent-delta va moliyaviy stress-test invariantlarini pytest orqali avtomatik tekshirish hamda pyproject.toml (qwt-envecn CLI) va 
PyInstaller --onedir + Inno Setup orqali tezkor Windows o'rnatuvchisini (QwatLab_ENV_ECN_v2.0.0_Setup.exe) chiqarish.
v1.1.4 versiyasining ilmiy o‘rni

Ushbu platforma O'zbekiston OAK 05.05.01 va xalqaro Scopus Q1 darajasidagi energetika hamda elektr transporti tadqiqotlari uchun ochiq kodli, to'liq tekshiriladigan (reproducible) 
hisoblash muhiti sifatida xizmat qiladi. Stexiometrik 0.00% IPCC uglerod balansi, 2026-yil haqiqiy taqvim dinamikasi, Universal SDL batareya fizikasi va 05.05.01 yagona energetik shkalasi 
orqali tadqiqotchilar turli yoqilg'i tizimlarining TTW energiya samaradorligi, batareya degradatsiyasi va dekarbonizatsiya salohiyatini bevosita hamda ishonchli qiyoslash imkoniyatiga ega 
bo'ladilar.

🇬🇧 English Description
Software Platform Overview
QwatLab: EV Environment & Economy (TTW) v1.1.4 is a Python-based scientific computation platform designed for comparative Tank-to-Wheel (TTW) energy, emissions, battery degradation, 
and depot-infrastructure modeling of urban and suburban transit fleets (Chevrolet Damas II CNG/Gasoline, 12 m Diesel Bus Euro-5/6, 12 m CNG Bus Euro-5/6, and 12 m LFP Electric Bus). 
Serving as Program 5 in the QwatLab EV Digital-Twin Ecosystem (EGAD (DGU 69148) -> DCMG (DGU 63675) -> MADE -> SDL (v1.1.4 / v2.0.0) -> ENV-ECN (TTW) v1.1.4), it combines 4-season 
field counts, the official 2026 Uzbekistan calendar (PF-257 + university breaks), a 12-month gasoline/CNG schedule, and a Universal SDL battery aging bridge within a Streamlit 
5-menu locked workflow and headless --self-test verification CLI.

Core Computational and Analytical Features
* Empirical Field Data, 2026 Calendar & Fuel Schedule: Downloadable pre-filled .xlsx field template and smart parser for 36 bidirectional 10-minute counts (4 seasons x 3 time windows), 
official 2026 Uzbekistan calendar weighting (k_cal), 12-month Damas II winter gasoline/CNG allocation, and 0.5-20.0 year leap-year monthly simulation horizons.
* Universal SDL Integration Bridge (v1.1.4 & v2.0.0+): Automatic ingestion of QwatLab_SDL_v*_Master_Data.xlsx, multi-file CSV+JSON, .zip archives, or local directories; couples real 
R1-R5 multi-year SOH_pack(t) and R0_Growth_Factor(t) trajectories, derives physics-based seasonal alpha_R0, synchronizes pack capacity, DoD, AC/DC charger efficiency, and seasonal Wh/km, 
while maintaining 100% standalone operation when no SDL files are attached.
* TTW Energy Balance & Unified 05.05.01 Energy Metrics: Seasonal ICE HVAC symmetry (summer A/C and winter heating for 12 m buses; summer=1.00x and winter cold-start for unconditioned 
Damas II), passenger-mass traction correction (+4%/t), two-stage LFP resistance growth (beta_R1/beta_R2) or EOL replacement (SOH < 80%), and 7 unified energy-normalized indicators 
evaluated per Monte Carlo draw (Wh/pkm, Wh/km, pkm/kWh_TTW, kWh_TTW/100 pax-trip, corridor average power load MW, g CO2/kWh_TTW, mg PM2.5/kWh_TTW, and relative energy ratio k_E).
* Stoichiometric Emissions & Air-Quality Balance: Exact 0.00% IPCC (2019) stoichiometric CO2 mass conservation (2.008 kg/m3 CNG, 2.231 kg/L gasoline, 2.660 kg/L diesel), EMEP/EEA 
(2023/2026) exhaust (NOx, CO, PM2.5, benzene C6H6) and non-exhaust (brake/tyre-road PM2.5, tire microplastics TSP with regenerative braking RBI reduction) inventories, and critical 
break-even grid carbon intensity (CI_BE).
* Transit Operations & Depot Infrastructure: Cross-section-independent per-direction PPHPD (50/50 split), calendar-average vs. weekday peak headways, road load (PCU-km), usable pack 
capacity (E_usable), annual vs. summer peak daily charge cycles (n_chg), 1-24 h/day shift configurations, and separated overnight 1-to-1 (Depot_Peak_MW_1to1, 80 kW) vs. shared rapid 
(Depot_Peak_MW_Shared, 150 kW) depot peak power with charging feasibility tracking.
* Stochastic Sensitivity, Visualization & Export: Common Random Numbers (CRN) + Latin Hypercube Sampling (LHS) Monte Carlo (N = 2,000 - 20,000, P5-P50-P95), unified-baseline OAT Tornado 
sensitivity, Global Sensitivity Analysis (Spearman rank rho & R^2 %), break-even occupancy (O_BE), interactive Plotly previews, and complete .xlsx, .csv, .json, .txt, 
Execution_Audit_Log.txt, and .zip archive exports.

Software Architecture Evolution and Modularization Plan
The roadmap from v1.1.4 to the next-generation v2.0.0 (Universal EV Environmental, Techno-Economic [TEA] & Component-Upgrade [A/B Delta] Forecasting Platform) is structured into 
3 stages:

Stage 1. Modular src/-layout architecture and full separation of GUI from the computational kernel (v2.0.0):
Refactoring the single-file Streamlit engine into 11 strictly isolated, GUI-free computation and export modules callable via CLI, pytest, and Python API, paired with a dedicated 
PySide6 (Qt6) desktop layer:
1. core/ (schema + store) – Pydantic v2 validation schemas, 3-mode configuration, cascading invalidation, UZS/USD/EUR unit system, and Execution_Audit_Log.
2. io/ecosystem_bridge.py – Universal SDL (v1.1.4/v2.0.0+), MADE, and field Excel loader supporting R1-R5 and paired A/B simulation files.
3. physics/component_delta.py – Cascading mass-energy-degradation A/B Delta engine quantifying single- or multi-component EV upgrades against an unchanged baseline EV.
4. physics/universal_vehicle.py – Scalable 20 kg to 40,000 kg vehicle energy, seasonal HVAC, and SOH/R0 engine across BEV, PHEV, HEV, Gasoline, LPG, CNG, and Diesel powertrains.
5. physics/fleet_depot.py – Single-vehicle (vkm), passenger corridor (pkm), and freight (tkm) demand modes, 2026-2046 leap-year calendar, 50/50 PPHPD, weekday headways, 
and 1-to-1 vs. Shared depot MW sizing.
6. physics/emissions_ipcc.py – Exact 0.00% IPCC CO2, NOx/PM2.5/CO/Benzene, ICE aging, RBI brake-wear reduction, CI_BE, and O_BE engine.
7. economics/tco_upgrade.py – Total Cost of Ownership (CAPEX, learning-curve EOL battery replacement, TOU + Demand Charge, M&R, salvage/second-life BESS value) and Component Upgrade-ROI.
8. economics/capital_finance.py – 1-20 year cash flows, FNPV, FIRR/MIRR, SPP/DPP, BCR, LCOP/LCOM/LCOT, credit/leasing annuities, Fisher real/nominal discounting, and FX stress testing.
9. economics/externalities_mac.py – Marginal Abatement Cost (MAC), Social Cost of Carbon (SCC), carbon credits, urban health externalities, PCU/VoTT congestion savings, societal ENPV, and 
EBCR.
10. analytics/monte_carlo_forecast.py – Unified CRN + LHS (N_MC <= 20,000), 1-20 year stochastic trajectories, P(NPV > 0), VaR_95/CVaR_95, OAT Tornado, Spearman GSA, and 2D break-even 
heatmaps.
11. io/export_hub.py – Canonical Plotter v1.1.4 ZIP/JSON compatibility, formula-driven 20-year TEA_Executive_Workbook.xlsx, booktabs .tex and .docx executive reports, and SHA-256 
manifests.
12. ui/ – PySide6 (Qt6) 9-menu desktop interface with asynchronous QThread workers and live Matplotlib previews.

Stage 2. Three universal analysis modes and the EV Component-Delta (A/B) cascade engine:
Scaling beyond a single bus corridor to 5 universal vehicle classes (20-400 kg light e-mobility, 1.2-2.5 t cars/taxis, 1.5-3.5 t LCV/Damas, 8-18 m buses, and 5-40 t heavy
freight/mining EVs) across three integrated modes: Mode A (Universal EV vs. ICE/HEV/PHEV), Mode B (Component-Delta A/B forecasting across 8 EV subsystems — battery chemistry, 
active BMS, BTMS/heat pump, SiC inverter, motor/gearbox, regenerative braking, aero/body/tires, and charger/aux — outputting NPV_comp, DPP_comp, and maximum break-even component 
cost C_comp,max), and Mode C (Corridor, Fleet, Calendar & Depot infrastructure).

Stage 3. Full Techno-Economic (TEA) synthesis, PySide6 (Qt6) 9-menu desktop suite & .exe distribution:
Unifying Operator (TCO), Investor/Bank (FNPV/FIRR/DPP), and Societal (MAC/SCC/ENPV) economics inside a 9-menu cascading-safety PySide6 (Qt6) desktop application, enforcing 
automated pytest V&V invariants (physics, component-delta, and financial stress tests), and packaging via pyproject.toml (qwt-envecn CLI) and PyInstaller --onedir + Inno Setup 
(QwatLab_ENV_ECN_v2.0.0_Setup.exe).
Scientific Role of Version 1.1.4

This platform serves as an open-source, reproducible computational environment for energy systems (OAK 05.05.01) and electrified transit research. By unifying exact IPCC carbon 
conservation, 2026 calendar dynamics, real SDL battery degradation physics, and a common energy-normalized TTW framework, version 1.1.4 enables researchers to transparently evaluate 
fleet energy efficiency, battery aging, and urban decarbonization pathways.