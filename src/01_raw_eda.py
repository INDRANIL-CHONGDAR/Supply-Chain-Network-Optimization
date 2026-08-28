import pandas as pd, numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import seaborn as sns
from scipy.sparse import coo_matrix
from scipy.optimize import linprog

xls = pd.ExcelFile('Supply_chain_logistics_problem.xlsx')
orders = pd.read_excel(xls, 'OrderList')
fr_raw = pd.read_excel(xls, 'FreightRates')
whc_raw = pd.read_excel(xls, 'WhCosts')
whcap_raw = pd.read_excel(xls, 'WhCapacities')
ppp = pd.read_excel(xls, 'ProductsPerPlant')
plantpts = pd.read_excel(xls, 'PlantPorts')
vmi = pd.read_excel(xls, 'VmiCustomers')

print("=== RAW SHAPES ===")
print("orders", orders.shape, "fr", fr_raw.shape, "whc", whc_raw.shape, "whcap", whcap_raw.shape, "ppp", ppp.shape, "plantpts", plantpts.shape, "vmi", vmi.shape)
print("distinct SKUs:", orders['Product ID'].nunique())
print("distinct plants in ppp:", ppp['Plant Code'].nunique())
print("distinct plants used in orders (Plant Code col):", orders['Plant Code'].nunique())
print("destination ports:", orders['Destination Port'].unique())
print("total demand units:", orders['Unit quantity'].sum())

# ===== RAW EDA (BEFORE any cleaning/joins) =====
print("\n=== RAW MISSING VALUES ===")
tables_raw = {'OrderList': orders, 'FreightRates': fr_raw, 'WhCosts': whc_raw,
              'WhCapacities': whcap_raw, 'ProductsPerPlant': ppp, 'PlantPorts': plantpts}
missing = pd.DataFrame({name: df.isna().mean() for name, df in tables_raw.items()}).T
print(missing)

fig, ax = plt.subplots(figsize=(11, 5))
sns.heatmap(missing, annot=True, fmt='.1%', cmap='Reds', cbar_kws={'label': '% missing'}, ax=ax)
ax.set_title('Missing-value rate by table and column (raw, pre-cleaning)')
plt.tight_layout(); plt.savefig('eda_missing_values.png', dpi=150); plt.close()

print("\nFreightRates rate/tpt null or zero rows:", ((fr_raw['rate'].isna()) | (fr_raw['rate']==0) | (fr_raw['tpt_day_cnt'].isna()) | (fr_raw['tpt_day_cnt']==0)).sum(), "of", len(fr_raw))

# Raw freight rate vs weight bracket (before dropping bad rows)
fig, ax = plt.subplots(figsize=(9, 5))
sns.scatterplot(data=fr_raw, x='minm_wgh_qty', y='rate', hue='mode_dsc', alpha=0.5, ax=ax)
ax.set_xscale('log')
ax.set_xlabel('Minimum weight bracket, kg (log scale)')
ax.set_ylabel('Rate ($/kg)')
ax.set_title('Freight rate vs. weight bracket, by carrier mode (raw)')
plt.tight_layout(); plt.savefig('eda_rate_vs_weight_bracket.png', dpi=150); plt.close()

# capacity vs demand (raw, pre-scoping) -- uses full order book
plant_capacity_full = whcap_raw.set_index('Plant ID')['Daily Capacity '] * 150
plant_demand_full = (
    orders.merge(ppp, on='Product ID', suffixes=('_order','_ppp'))
    .groupby('Plant Code_ppp')['Unit quantity'].sum()
)
comp = pd.DataFrame({'capacity_150d': plant_capacity_full, 'demand_if_all_assigned': plant_demand_full}).dropna()
print("\n=== CAPACITY VS DEMAND (raw, all SKUs) ===")
print(comp)
total_cap = plant_capacity_full.reindex(comp.index).sum()
total_dem = comp['demand_if_all_assigned'].sum()
print("total 150d capacity (active plants):", total_cap, "total demand assignable:", total_dem, "ratio:", total_dem/total_cap)

fig, ax = plt.subplots(figsize=(9, 5))
comp.plot(kind='bar', ax=ax, logy=True)
ax.set_ylabel('Units (log scale)')
ax.set_title('Plant capacity (150-day horizon) vs. total addressable demand')
plt.tight_layout(); plt.savefig('eda_capacity_vs_demand.png', dpi=150); plt.close()

# unit weight distribution (raw)
orders['unit_w'] = orders['Weight'] / orders['Unit quantity']
unit_weight_check = orders.groupby('Product ID')['unit_w'].agg(['median','mean','min','max'])
print("\nSKUs where max/min unit_w ratio > 2x:", (unit_weight_check['max'] / unit_weight_check['min'].replace(0,np.nan) > 2).sum())
unit_weight = orders.groupby('Product ID')['unit_w'].median()
fig, ax = plt.subplots(figsize=(9, 5))
sns.histplot(unit_weight, bins=60, log_scale=True, ax=ax)
ax.set_xlabel('Median unit weight (kg, log scale)')
ax.set_title('SKU-level unit weight distribution')
plt.tight_layout(); plt.savefig('eda_unit_weight_dist.png', dpi=150); plt.close()
print("unit weight range:", unit_weight.min(), unit_weight.max())

# shipping network
import networkx as nx
G = nx.DiGraph()
for p, port in plantpts.set_index('Plant Code')['Port'].items():
    G.add_node(f'PLANT:{p}', kind='plant'); G.add_node(f'PORT:{port}', kind='port')
    G.add_edge(f'PLANT:{p}', f'PORT:{port}', kind='plant_to_port')
lane_counts = fr_raw.groupby(['orig_port_cd', 'dest_port_cd']).size()
for (o, d), n in lane_counts.items():
    G.add_node(f'PORT:{o}', kind='port'); G.add_node(f'PORT:{d}', kind='port')
    G.add_edge(f'PORT:{o}', f'PORT:{d}', kind='freight_lane', weight=n)

fig, ax = plt.subplots(figsize=(10, 8))
pos = nx.spring_layout(G, seed=42, k=0.6)
plant_nodes = [n for n, d in G.nodes(data=True) if d['kind'] == 'plant']
port_nodes = [n for n, d in G.nodes(data=True) if d['kind'] == 'port']
nx.draw_networkx_nodes(G, pos, nodelist=plant_nodes, node_color='#4C72B0', node_shape='s', node_size=180, ax=ax, label='Plant')
nx.draw_networkx_nodes(G, pos, nodelist=port_nodes, node_color='#DD8452', node_shape='o', node_size=140, ax=ax, label='Port')
nx.draw_networkx_edges(G, pos, ax=ax, arrows=True, arrowsize=8, width=0.5, alpha=0.6)
nx.draw_networkx_labels(G, pos, font_size=6, ax=ax)
ax.legend(); ax.set_title('Supply chain network: plants -> origin ports -> destination ports')
plt.tight_layout(); plt.savefig('network_topology.png', dpi=150); plt.close()

print("\nDestination ports set:", orders['Destination Port'].unique())
print("largest SKU units:", orders.groupby('Product ID')['Unit quantity'].sum().max())
