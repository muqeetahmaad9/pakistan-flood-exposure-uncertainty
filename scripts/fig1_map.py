# Figure 1 - study area, flood fraction and people exposed (run in Colab after Notebooks 2-4; reads Drive EnvRisk)
import os, json, glob, numpy as np, matplotlib.pyplot as plt, geopandas as gpd
import rasterio.features
from rasterio.transform import from_origin
from matplotlib.colors import LogNorm, BoundaryNorm
import pandas as pd

BASE = '/content/drive/MyDrive/EnvRisk'
FIG = f'{BASE}/figures'; os.makedirs(FIG, exist_ok=True)
G = json.load(open(f'{BASE}/nb2/grid.json'))
X0, Y1, RES, NR, NC = G['X0'], G['Y1'], G['RES'], G['NR'], G['NC']
WIN = G['WINDOWS']; WN = list(WIN); W = 0                     # window 1 = peak
K1 = RES * 100                                               # ~1 km cell

# flood fraction (rule A, U-Net ensemble) on the 1 km grid
frac = np.full((NR * 10, NC * 10), np.nan, np.float32)
for fn in sorted(glob.glob(f'{BASE}/nb2/shard_*.npz')):
    z = np.load(fn); WA = z['water']; BP = z['both_pre']
    for i, (r, c) in enumerate(z['tiles']):
        f = (WA[i][-1, 1 + W].astype(np.float32) - BP[i][-1, W]) / 100.0
        frac[r * 10:(r + 1) * 10, c * 10:(c + 1) * 10] = f.reshape(10, 10, 10, 10).mean((1, 3))
expo = np.load(f'{BASE}/nb3/exposure_map_1km.npz')['MAP'][W]

dist = gpd.read_file(f'{BASE}/nb3/districts.geojson')
inside = rasterio.features.geometry_mask(dist.geometry, frac.shape, from_origin(X0, Y1, K1, K1), invert=True)
frac[~inside | (frac < 0.01)] = np.nan
expo = np.where(inside & (expo >= 1), expo, np.nan)

# district share of population exposed (peak window, WorldPop, rule R1, U-Net ensemble)
dx = pd.read_csv(f'{BASE}/nb3/district_exposure.csv')
dist = dist.merge(dx[['district', 'share exposed %']], on='district', how='left')
SB = [0, 5, 10, 20, 40, 60, 80]
snorm = BoundaryNorm(SB, plt.get_cmap('YlOrRd').N)

aois = []
for d in sorted(p for p in glob.glob(f'{BASE}/emsr629/*') if os.path.isdir(p)):
    f = [x for x in glob.glob(f'{d}/**/*', recursive=True)
         if 'areaofinterest' in os.path.basename(x).lower() and x.lower().endswith(('.shp', '.json', '.geojson'))]
    if f:
        tag = [t for t in os.path.basename(d).split('_') if t.startswith('AOI')][0]
        aois.append((tag, gpd.read_file(f[0]).to_crs(4326)))

ext =[X0, X0 + NC * 10 * K1, Y1 - NR * 10 * K1, Y1]
b = dist.total_bounds; pad = 0.15
plt.rcParams.update({'font.size': 8, 'axes.linewidth': 0.6})
fig, axs = plt.subplots(1, 3, figsize=(7.48, 5.6), constrained_layout=True)
ASP = 1 / np.cos(np.radians((b[1] + b[3]) / 2))
names = {'AOI01': 'Larkana', 'AOI02': 'Shikarpur', 'AOI03': 'Jacobabad'}
panels = [(frac, dict(cmap='Blues', vmin=0, vmax=1), 'Flooded fraction of 1 km cell',
           '(a) Flood extent, 13–25 Aug 2022'),
          (expo, dict(cmap='magma_r', norm=LogNorm(1, 1e4)), 'People exposed per 1 km cell (WorldPop)',
           '(b) People exposed'),
          (None, dict(cmap='YlOrRd', norm=snorm), 'Share of district population exposed (%)',
           '(c) Share exposed by district')]
for ax, (arr, kw, cl, title) in zip(axs, panels):
    ax.set_facecolor('white')
    dist.plot(ax=ax, color='#f0f0f0', edgecolor='none', zorder=0)
    if arr is None:   # panel c: district choropleth
        dist.plot(ax=ax, column='share exposed %', zorder=1, **kw)
        im = plt.cm.ScalarMappable(norm=kw['norm'], cmap=kw['cmap'])
        for _, r in dist[dist['share exposed %'] >= 40].iterrows():
            pt = r.geometry.representative_point()
            ax.text(pt.x, pt.y, f"{r['share exposed %']:.0f}", fontsize=6, ha='center', va='center', zorder=4,
                    color='white' if r['share exposed %'] >= 60 else '#191919')
    else:
        im = ax.imshow(arr, extent=ext, interpolation='nearest', zorder=1, **kw)
    dist.boundary.plot(ax=ax, color='#555555', lw=0.3, zorder=2)
    for tag, g in (aois if arr is not None else []):
        g.boundary.plot(ax=ax, color='#d62728', lw=0.8, zorder=3)
        if ax is axs[0]:
            x0, y0, x1, y1 = g.total_bounds
            ax.text(x1 + 0.06, (y0 + y1) / 2, names.get(tag, tag), color='#b2182b', fontsize=6, va='center', zorder=4,
                    bbox=dict(boxstyle='round,pad=0.15', fc='white', ec='none', alpha=0.85))
    ax.set_aspect(ASP, adjustable='box'); ax.set_xlim(b[0] - pad, b[2] + pad); ax.set_ylim(b[1] - pad, b[3] + pad)
    ax.set_title(title, fontsize=8, loc='left'); ax.set_xlabel('Longitude (°E)', fontsize=7)
    ax.tick_params(labelsize=6.5)
    cb = fig.colorbar(im, ax=ax, orientation='horizontal', shrink=0.95, pad=0.02, aspect=25)
    cb.set_label(cl, fontsize=6.5); cb.ax.tick_params(labelsize=6)
axs[0].set_ylabel('Latitude (°N)', fontsize=7)
for a in axs[1:]: a.set_ylabel(''); a.tick_params(labelleft=False)
fig.savefig(f'{FIG}/Figure_1.png', dpi=400)
fig.savefig(f'{FIG}/Figure_1.pdf')
plt.show()
print(dist[['district', 'share exposed %']].sort_values('share exposed %', ascending=False).head(8).round(1).to_string(index=False))
print('Figure 1 saved; flooded km2 approx:', np.nansum(frac) * (K1 * 111.32) ** 2 * np.cos(np.radians(26.5)))
