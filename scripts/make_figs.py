"""Figures 2-4 for the Environmental Risk manuscript.
Inputs (copied from Drive EnvRisk/nb3 into data/nb3): fig2_data.csv, variance_robustness.csv,
district_exposure_all_windows.csv; UNOSAT district table in data/unosat_csv (converted from the xlsx).
Usage: python make_figs.py <paper folder>
"""
import sys, os, csv, math
import numpy as np, pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt

BASE = sys.argv[1]
D = f'{BASE}/data/nb3'
OUT = f'{BASE}/figures'
os.makedirs(OUT, exist_ok=True)

INK, INK2, GRID = '#191919', '#666666', '#e3e3e3'
SLOT = ['#257de0', '#f47230', '#00b894', '#f2a600', '#ee7fac', '#008a17']
plt.rcParams.update({'font.family': 'Arial', 'font.size': 8, 'axes.edgecolor': INK2, 'axes.labelcolor': INK,
                     'xtick.color': INK2, 'ytick.color': INK2, 'axes.linewidth': 0.6, 'xtick.major.width': 0.6,
                     'ytick.major.width': 0.6, 'legend.frameon': False, 'savefig.dpi': 400})
FULL_W = 7.48  # inches = 190 mm (full page width)

def save(fig, name):
    fig.savefig(f'{OUT}/{name}.png', dpi=400, facecolor='white')
    fig.savefig(f'{OUT}/{name}.pdf', facecolor='white')
    plt.close(fig)
    print('saved', name)

# ---------------------------------------------------------------- UNOSAT district totals (crosswalked)
XW = {'Larkana': ['LARKANA', 'KAMBAR SHAHDAD KOT'], 'Jacobabad': ['JACOBABAD', 'KASHMORE'], 'Shikarpur': ['SHIKARPUR'],
      'Khairpur': ['KHAIRPUR'], 'Naushahro Feroze': ['NAUSHAHRO FEROZE'], 'Dadu': ['DADU', 'JAMSHORO'],
      'Hyderabad': ['HYDERABAD', 'MATIARI', 'TANDO ALLAHYAR', 'TANDO MUHAMMAD KHAN'], 'Sukkur': ['SUKKUR'],
      'Sanghar': ['SANGHAR'], 'Jaffarabad': ['JAFFARABAD', 'SOHBATPUR'], 'Ghotki': ['GHOTKI'],
      'Nawabshah': ['SHAHEED BENAZIR ABAD'], 'Mirpur Khas': ['MIRPUR KHAS'], 'Thatta': ['THATTA', 'SUJAWAL'],
      'Badin': ['BADIN'], 'Umer Kot': ['UMER KOT'], 'Rajanpur': ['RAJANPUR'], 'Dera Ghazi Khan': ['DERA GHAZI KHAN'],
      'Nasirabad': ['NASIRABAD'], 'Bolan': ['KACHHI'], 'Jhal Magsi': ['JHAL MAGSI'], 'Tharparkar': ['THARPARKAR'],
      'Karachi': ['CENTRAL KARACHI', 'EAST KARACHI', 'KORANGI KARACHI', 'MALIR KARACHI', 'SOUTH KARACHI', 'WEST KARACHI']}
un = {}
for x in csv.reader(open(f'{BASE}/data/unosat_csv/Statistics__of_district_level.csv', encoding='utf-8')):
    if len(x) > 11 and x[0].strip() and x[2].replace('.', '', 1).replace('E', '').replace('-', '').isdigit():
        un[x[0].strip()] = (float(x[2]), float(x[6]), float(x[11]))  # population, exposed 25-31 Aug, exposed 1-7 Sep
dx = pd.read_csv(f'{D}/district_exposure_all_windows.csv')
dx['name'] = dx.district.str.split('|').str[1].str.strip()
dx.loc[dx.name.str.startswith('Karachi') | (dx.name == 'Malir'), 'name'] = 'Karachi'
ours = dx.groupby('name').sum(numeric_only=True)
cmp_rows = []
for n, parts in XW.items():
    cmp_rows.append(dict(district=n, unosat_pop=sum(un[p][0] for p in parts), unosat_aug=sum(un[p][1] for p in parts),
                         unosat_sep=sum(un[p][2] for p in parts),
                         **{f'ours_{w}': ours.loc[n, f'WorldPop {w}'] for w in ['w1', 'w2', 'w3', 'w4', 'max']}))
cmp = pd.DataFrame(cmp_rows)
cmp.to_csv(f'{BASE}/data/unosat_vs_ours_district_allwindows.csv', index=False)
UN_AUG, UN_SEP = cmp.unosat_aug.sum() / 1e6, cmp.unosat_sep.sum() / 1e6
print(f'UNOSAT for study area: 25-31 Aug {UN_AUG:.2f} M, 1-7 Sep {UN_SEP:.2f} M')
for w in ['w1', 'w2', 'max']:
    a, b = cmp[f'ours_{w}'], cmp.unosat_aug
    print(f'  ours {w}: total {a.sum() / 1e6:.2f} M | Pearson {np.corrcoef(a, b)[0, 1]:.3f} | '
          f'Spearman {a.rank().corr(b.rank()):.3f} | median ratio UNOSAT/ours {np.median(b / a.clip(lower=1)):.2f}')

# ---------------------------------------------------------------- Figure 2: exposure by date x rule x population map
f2 = pd.read_csv(f'{D}/fig2_data.csv')
WL = ['w1', 'w2', 'w3', 'w4', 'max']
XL = ['13–25\nAug', '25 Aug–\n6 Sep', '6–18\nSep', '18–30\nSep', 'Max of\nall dates']
RL = {'R1': 'R1 area-weighted', 'R2': 'R2 any flooded pixel', 'R3': 'R3 majority (100 m)', 'R4': 'R4 majority (1 km)'}
pops = ['WorldPop', 'GHSL', 'Meta HRSL']
fig, axs = plt.subplots(1, 3, figsize=(FULL_W, 2.9), sharey=True)
x = np.arange(len(WL))
for j, (ax, pn) in enumerate(zip(axs, pops)):
    for i, rk in enumerate(RL):
        s = f2[(f2['pop'] == pn) & f2.rule.str.startswith(rk)].set_index('window').loc[WL]
        if rk in ('R1', 'R2'):
            ax.fill_between(x, s['min'] / 1e6, s['max'] / 1e6, color=SLOT[i], alpha=0.18, lw=0)
        ax.plot(x, s.unet_ens / 1e6, color=SLOT[i], lw=2, marker='o', ms=4, mec='white', mew=0.8,
                label=RL[rk], zorder=3)
    if pn == 'WorldPop':
        ax.plot([1], [UN_AUG], marker='*', ms=11, color=INK, mec='white', mew=0.6, ls='none', zorder=5,
                label='UNOSAT (WorldPop, 25–31 Aug / 1–7 Sep)')
        ax.plot([1.5], [UN_SEP], marker='*', ms=11, color=INK, mec='white', mew=0.6, ls='none', zorder=5)
        ax.text(1.25, UN_AUG + 1.2, 'UNOSAT', ha='center', fontsize=7, color=INK)
    ax.set_title(f'({"abc"[j]}) {pn}', loc='left', fontsize=8.5, color=INK, fontweight='bold')
    ax.set_xticks(x, XL, fontsize=7)
    ax.grid(axis='y', color=GRID, lw=0.6); ax.set_axisbelow(True)
    for sp in ['top', 'right']: ax.spines[sp].set_visible(False)
axs[0].set_ylabel('People exposed (million)')
axs[0].set_ylim(0, None)
h, l = axs[0].get_legend_handles_labels()
fig.legend(h, l, loc='lower center', ncol=5, fontsize=7, bbox_to_anchor=(0.5, -0.01), handlelength=1.6, columnspacing=1.2)
fig.tight_layout(rect=(0, 0.08, 1, 1))
save(fig, 'Figure_2')

# ---------------------------------------------------------------- Figure 3: variance shares (robustness)
rob = pd.read_csv(f'{D}/variance_robustness.csv', index_col=0)
order = ['all (paper)', 'no R2 any-pixel', 'no max window', 'no GHSL', 'no R2+max+GHSL', 'only U-Net', 'only DeepLabV3+',
         'all (paper) [log]']
lab = {'all (paper)': 'All 1,800 combinations', 'no R2 any-pixel': 'Without rule R2', 'no max window': 'Without "max" date',
       'no GHSL': 'Without GHSL', 'no R2+max+GHSL': 'Without R2, "max" and GHSL', 'only U-Net': 'U-Net models only',
       'only DeepLabV3+': 'DeepLabV3+ models only', 'all (paper) [log]': 'All, log scale'}
comp = [('rule', 'Counting rule'), ('window', 'Image date'), ('pop', 'Population map'), ('model', 'AI model'),
        ('ref', 'Flood reference'), ('interactions', 'Interactions')]
ccol = SLOT[:5] + ['#b4b4b4']
r = rob.loc[order]
fig, ax = plt.subplots(figsize=(FULL_W, 3.0))
y = np.arange(len(order))[::-1]
left = np.zeros(len(order))
for (c, cl), col in zip(comp, ccol):
    v = r[c].clip(lower=0).values
    ax.barh(y, v, left=left, color=col, height=0.62, edgecolor='white', linewidth=1.2, label=cl)
    for yi, li, vi in zip(y, left, v):
        if vi >= 7:
            ax.text(li + vi / 2, yi, f'{vi:.0f}', ha='center', va='center', fontsize=7,
                    color='white' if col in ('#257de0', '#008a17') else INK)
    left += v
ax.set_yticks(y, [lab[o] for o in order])
ax.set_xlim(0, 100); ax.set_xlabel('Share of variance in exposed population (%)')
for sp in ['top', 'right', 'left']: ax.spines[sp].set_visible(False)
ax.tick_params(axis='y', length=0)
ax.legend(ncol=6, loc='lower center', bbox_to_anchor=(0.42, 1.0), fontsize=7, handlelength=1.2, columnspacing=1.0)
fig.tight_layout()
save(fig, 'Figure_3')

# ---------------------------------------------------------------- Figure 4: district comparison with UNOSAT
fig, axs = plt.subplots(1, 2, figsize=(FULL_W, 3.3))
ax = axs[0]
a, b = cmp.ours_w2 / 1e6, cmp.unosat_aug / 1e6
lim = (0.01, 5)
ax.plot(lim, lim, color=INK2, lw=0.8, ls='--'); ax.text(3.0, 2.0, '1:1', color=INK2, fontsize=7)
ax.plot(lim, [2 * v for v in lim], color=INK2, lw=0.8, ls=':'); ax.text(0.012, 0.03, '2:1', color=INK2, fontsize=7)
ax.scatter(a, b, s=26, color=SLOT[0], edgecolor='white', linewidth=0.8, zorder=3)
for n, xa, yb in zip(cmp.district, a, b):
    if n in ('Larkana', 'Jacobabad', 'Badin', 'Tharparkar', 'Jhal Magsi', 'Bolan', 'Karachi', 'Dadu'):
        off = {'Larkana': (-34, 4), 'Jacobabad': (5, -6), 'Dadu': (5, -9), 'Karachi': (5, -3)}.get(n, (5, -3))
        ax.annotate(n, (xa, yb), xytext=off, textcoords='offset points', fontsize=6.5, color=INK)
ax.set_xscale('log'); ax.set_yscale('log'); ax.set_xlim(*lim); ax.set_ylim(*lim)
from matplotlib.ticker import FixedLocator, FuncFormatter
for axis in (ax.xaxis, ax.yaxis):
    axis.set_major_locator(FixedLocator([0.01, 0.1, 1]))
    axis.set_major_formatter(FuncFormatter(lambda v, _: f'{v:g}'))
ax.set_xlabel('This study, 25 Aug–6 Sep (million, R1)'); ax.set_ylabel('UNOSAT, 25–31 Aug (million)')
ax.set_title('(a) People exposed per district', loc='left', fontsize=8.5, fontweight='bold', color=INK)
rho = a.rank().corr(b.rank())
ax.text(0.03, 0.95, f'Spearman ρ = {rho:.2f}\nn = {len(cmp)}', transform=ax.transAxes, va='top', fontsize=7, color=INK)
ax = axs[1]
tot = [('R1, A\n(baseline)', cmp.ours_w2.sum() / 1e6)]
f2w = f2[(f2['pop'] == 'WorldPop') & (f2.window == 'w2')].set_index('rule')
f2m = f2[(f2['pop'] == 'WorldPop') & (f2.window == 'max')].set_index('rule')
rr = [i for i in f2w.index if i.startswith('R2')][0]
bars = [('Ours\nR1\n25 Aug–6 Sep', f2w.loc[[i for i in f2w.index if i.startswith('R1')][0], 'unet_ens'] / 1e6, SLOT[0]),
        ('Ours\nR2\n25 Aug–6 Sep', f2w.loc[rr, 'unet_ens'] / 1e6, SLOT[1]),
        ('Ours\nR2\nmax of dates', f2m.loc[rr, 'unet_ens'] / 1e6, SLOT[1]),
        ('UNOSAT\n\n25–31 Aug', UN_AUG, INK2), ('UNOSAT\n\n1–7 Sep', UN_SEP, INK2)]
xb = np.arange(len(bars))
ax.bar(xb, [v for _, v, _ in bars], color=[c for _, _, c in bars], width=0.6, edgecolor='white')
for xi, (_, v, _) in zip(xb, bars):
    ax.text(xi, v + 0.3, f'{v:.1f}', ha='center', fontsize=7, color=INK)
ax.set_xticks(xb, [t for t, _, _ in bars], fontsize=6.5)
ax.set_ylabel('People exposed, study area (million)')
ax.set_title('(b) Study-area total, WorldPop', loc='left', fontsize=8.5, fontweight='bold', color=INK)
ax.grid(axis='y', color=GRID, lw=0.6); ax.set_axisbelow(True)
for a_ in axs:
    for sp in ['top', 'right']: a_.spines[sp].set_visible(False)
fig.tight_layout()
save(fig, 'Figure_4')
