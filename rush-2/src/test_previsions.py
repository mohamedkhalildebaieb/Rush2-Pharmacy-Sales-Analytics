import pandas as pd
import numpy as np
import traceback
from pathlib import Path
from analysis.graphiques import ajouter_feuille_previsions_excel

analyse_mensuelle = pd.read_csv(Path('../data/processed/ANALYSE_MENSUELLE.csv'))
analyse_mensuelle['date'] = pd.to_datetime(analyse_mensuelle['date'].astype(str))
DATE_TEST = pd.Timestamp('2019-09-30')

res = []
for code, g in analyse_mensuelle.groupby('code_atc'):
    g = g.sort_values('date')
    reel = g.loc[g['date'] == DATE_TEST, 'quantite'].iloc[0]
    naive = g.loc[g['date'] == pd.Timestamp('2018-09-30'), 'quantite'].iloc[0]
    mobile = g[g['date'] < DATE_TEST].tail(3)['quantite'].mean()
    res.append({'code_atc': code, 'valeur_reelle': reel,
                'prevision_naive_saisonniere': naive,
                'prevision_moyenne_mobile': mobile})
comparaison = pd.DataFrame(res)

bt = []
for code, g in analyse_mensuelle.groupby('code_atc'):
    g = g.sort_values('date')
    for date in g.loc[(g['date'] >= pd.Timestamp('2018-01-31')) & (g['date'] <= DATE_TEST), 'date']:
        hist = g[g['date'] < date]
        reel = g.loc[g['date'] == date, 'quantite'].iloc[0]
        nv = g.loc[g['date'] == date - pd.DateOffset(years=1), 'quantite']
        if nv.empty:
            continue
        mv = hist.tail(3)['quantite'].mean()
        bt.append({'code_atc': code, 'methode': 'Naive saisonniere',
                   'MAE': abs(reel - nv.iloc[0]),
                   'RMSE': float(np.sqrt((reel - nv.iloc[0])**2)),
                   'MAPE (%)': abs(reel - nv.iloc[0]) / abs(reel) * 100})
        bt.append({'code_atc': code, 'methode': 'Moyenne mobile',
                   'MAE': abs(reel - mv),
                   'RMSE': float(np.sqrt((reel - mv)**2)),
                   'MAPE (%)': abs(reel - mv) / abs(reel) * 100})

eval_bt = (pd.DataFrame(bt)
           .groupby(['code_atc', 'methode'])[['MAE', 'RMSE', 'MAPE (%)']]
           .mean()
           .reset_index())

print("comparaison OK:", comparaison.shape)
print("eval_bt OK:", eval_bt.shape)

try:
    ajouter_feuille_previsions_excel(
        Path('../excel/Modele_Decisionnel_Pharma.xlsx'),
        comparaison,
        eval_bt
    )
    print("SUCCES - feuille PREVISIONS ajoutee")
except Exception:
    traceback.print_exc()
