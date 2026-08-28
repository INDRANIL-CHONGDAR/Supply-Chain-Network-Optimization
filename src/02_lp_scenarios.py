import pandas as pd, numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from scipy.sparse import coo_matrix
from scipy.optimize import linprog

xls = pd.ExcelFile('Supply_chain_logistics_problem.xlsx')
orders = pd.read_excel(xls, 'OrderList')
fr = pd.read_excel(xls, 'FreightRates')
whc = pd.read_excel(xls, 'WhCosts').set_index('WH')['Cost/unit'].to_dict()
whcap = pd.read_excel(xls, 'WhCapacities').set_index('Plant ID')['Daily Capacity '].to_dict()
ppp = pd.read_excel(xls, 'ProductsPerPlant')
plantports = pd.read_excel(xls, 'PlantPorts').set_index('Plant Code')['Port'].to_dict()

# --- cleaning ---
orders['unit_w'] = orders['Weight'] / orders['Unit quantity']
unit_weight = orders.groupby('Product ID')['unit_w'].median().to_dict()

fr_clean = fr[(fr['rate'].notna()) & (fr['rate']>0) & (fr['tpt_day_cnt'].notna()) & (fr['tpt_day_cnt']>0)]
fr_lanes = {key: list(zip(g['Carrier'], g['rate'], g['tpt_day_cnt'])) for key, g in fr_clean.groupby(['orig_port_cd','dest_port_cd'])}

compat = ppp.groupby('Product ID')['Plant Code'].apply(list).to_dict()

# --- scoping: 120 lowest-aggregate-demand SKUs ---
sku_totals = orders.groupby('Product ID')['Unit quantity'].sum().sort_values()
scope_skus = sku_totals.head(120).index.tolist()
scope_demand_total = sku_totals.head(120).sum()
print("scope SKUs:", len(scope_skus), "total units:", scope_demand_total)

demand = (orders[orders['Product ID'].isin(scope_skus)]
          .groupby(['Product ID','Destination Port'])['Unit quantity'].sum().reset_index())
demand.columns = ['product','dest','qty']
print("demand rows:", len(demand))

def compatible_plants(prod):
    return compat.get(prod, [])

var_idx = []
for _, row in demand.iterrows():
    prod, dest, qty = row['product'], row['dest'], row['qty']
    w = unit_weight.get(prod, 0.0)
    for p in compatible_plants(prod):
        port = plantports.get(p)
        lanes = fr_lanes.get((port, dest))
        if not lanes: continue
        for carrier, rate, tpt in lanes:
            var_idx.append((p, prod, carrier, dest, qty, w, rate, tpt))

print("num candidate routes:", len(var_idx))
plants_used = sorted({p for (p,*_r) in var_idx})
print("plants used:", plants_used, len(plants_used))

num_vars = len(var_idx)
prod_dest_pairs = list(demand[['product','dest']].itertuples(index=False, name=None))
pd_index = {pd_: i for i, pd_ in enumerate(prod_dest_pairs)}

eq_rows, eq_cols = [], []
for j, (p, prod, carr, d, qty, w, rate, tpt) in enumerate(var_idx):
    i = pd_index[(prod, d)]
    eq_rows.append(i); eq_cols.append(j)
b_eq = np.array([qty for (_, qty) in [( (prod,dest), qty) for prod,dest,qty in demand.itertuples(index=False, name=None)]])
# safer: build b_eq directly aligned to prod_dest_pairs order
b_eq = np.array([demand.set_index(['product','dest']).loc[pdpair,'qty'] for pdpair in prod_dest_pairs])

plant_index = {p:i for i,p in enumerate(plants_used)}
cap_rows, cap_cols = [], []
for j, (p, prod, carr, d, qty, w, rate, tpt) in enumerate(var_idx):
    cap_rows.append(plant_index[p]); cap_cols.append(j)
H = 150
b_ub = np.array([whcap[p]*H for p in plants_used])

A_eq = coo_matrix((np.ones(num_vars), (eq_rows, eq_cols)), shape=(len(prod_dest_pairs), num_vars)).tocsr()
A_ub = coo_matrix((np.ones(num_vars), (cap_rows, cap_cols)), shape=(len(plants_used), num_vars)).tocsr()

def solve(lam):
    c_obj = np.array([whc[p] + rate*w + lam*tpt for (p, prod, carr, d, qty, w, rate, tpt) in var_idx])
    res = linprog(c_obj, A_ub=A_ub, b_ub=b_ub, A_eq=A_eq, b_eq=b_eq, bounds=[(0,None)]*num_vars, method='highs')
    return res, c_obj

import time
t0=time.time()
res0, c_obj0 = solve(0.0)
t1=time.time()
print("Scenario 1 (baseline) status:", res0.status, res0.message, "time:", t1-t0)
total_cost0 = sum((whc[p]+rate*w)*x for (p,prod,carr,d,qty,w,rate,tpt),x in zip(var_idx,res0.x))
avg_tpt0 = np.average([tpt for (*_r,tpt) in var_idx], weights=res0.x)
print("Baseline total_cost:", total_cost0, "avg_tpt:", avg_tpt0)

# Scenario 2: expand capacity of PLANT03/04/12 by 50%
b_ub2 = b_ub.copy()
for p in ['PLANT03','PLANT04','PLANT12']:
    if p in plant_index:
        b_ub2[plant_index[p]] *= 1.5
res2 = linprog(c_obj0, A_ub=A_ub, b_ub=b_ub2, A_eq=A_eq, b_eq=b_eq, bounds=[(0,None)]*num_vars, method='highs')
total_cost2 = sum((whc[p]+rate*w)*x for (p,prod,carr,d,qty,w,rate,tpt),x in zip(var_idx,res2.x))
avg_tpt2 = np.average([tpt for (*_r,tpt) in var_idx], weights=res2.x)
print("Scenario2 total_cost:", total_cost2, "avg_tpt:", avg_tpt2, "identical to baseline?", np.allclose(res0.x,res2.x))

# Scenario 3: lambda = 5.0
res5, c_obj5 = solve(5.0)
total_cost5 = sum((whc[p]+rate*w)*x for (p,prod,carr,d,qty,w,rate,tpt),x in zip(var_idx,res5.x))
avg_tpt5 = np.average([tpt for (*_r,tpt) in var_idx], weights=res5.x)
print("Scenario3 total_cost:", total_cost5, "avg_tpt:", avg_tpt5)

# plant utilization for scenario 1
util = {}
for p in plants_used:
    used = sum(x for (pp,*_r),x in zip(var_idx,res0.x) if pp==p)
    cap = whcap[p]*H
    util[p] = (used, cap, used/cap*100 if cap else 0)
util_df = pd.DataFrame(util, index=['units_used','capacity_150d','pct']).T.sort_values('units_used', ascending=False)
print(util_df)

# --- 5.4 cost composition ---
wh_cost = sum(whc[idx[0]]*xi for idx,xi in zip(var_idx,res0.x))
freight_cost = sum(idx[6]*idx[5]*xi for idx,xi in zip(var_idx,res0.x))
print("wh_cost:", wh_cost, "freight_cost:", freight_cost, "sum:", wh_cost+freight_cost, "check vs total_cost0:", total_cost0)

fig, ax = plt.subplots(figsize=(6,5))
ax.bar(['Optimal solution'], [wh_cost], label='Warehousing', color='#4C72B0')
ax.bar(['Optimal solution'], [freight_cost], bottom=[wh_cost], label='Transportation', color='#DD8452')
ax.set_ylabel('Cost ($)'); ax.set_title('Cost composition of the optimal routing plan')
ax.legend()
plt.tight_layout(); plt.savefig('cost_composition.png', dpi=150); plt.close()

# --- 5.5 lambda sweep ---
lambdas = [0, 0.1, 0.5, 1.0, 2.5, 5.0, 10.0, 25.0]
frontier = []
for lam in lambdas:
    res, c_obj_l = solve(lam)
    total_cost = sum((whc[p]+rate*w)*x for (p,prod,carr,d,qty,w,rate,tpt),x in zip(var_idx,res.x))
    avg_tpt = np.average([tpt for (*_r,tpt) in var_idx], weights=res.x)
    frontier.append((lam, total_cost, avg_tpt))
    print("lambda", lam, "total_cost", total_cost, "avg_tpt", avg_tpt)

frontier_df = pd.DataFrame(frontier, columns=['lambda','total_cost','avg_transit_days'])
frontier_df.to_csv('frontier.csv', index=False)
fig, ax = plt.subplots(figsize=(8,6))
ax.scatter(frontier_df['avg_transit_days'], frontier_df['total_cost'])
for _, r in frontier_df.iterrows():
    ax.annotate(f"λ={r['lambda']}", (r['avg_transit_days'], r['total_cost']))
ax.set_xlabel('Average transit time (days)'); ax.set_ylabel('Total cost ($)')
ax.set_title('Cost / speed Pareto frontier across λ')
plt.tight_layout(); plt.savefig('pareto_frontier.png', dpi=150); plt.close()

util_df.to_csv('utilization.csv')
print("DONE")
