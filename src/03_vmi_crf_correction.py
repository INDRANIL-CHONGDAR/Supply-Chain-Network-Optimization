import pandas as pd, numpy as np
from scipy.sparse import coo_matrix
from scipy.optimize import linprog

xls = pd.ExcelFile('Supply_chain_logistics_problem.xlsx')
orders = pd.read_excel(xls, 'OrderList')
fr = pd.read_excel(xls, 'FreightRates')
whc = pd.read_excel(xls, 'WhCosts').set_index('WH')['Cost/unit'].to_dict()
whcap = pd.read_excel(xls, 'WhCapacities').set_index('Plant ID')['Daily Capacity '].to_dict()
ppp = pd.read_excel(xls, 'ProductsPerPlant')
plantports = pd.read_excel(xls, 'PlantPorts').set_index('Plant Code')['Port'].to_dict()
vmi = pd.read_excel(xls, 'VmiCustomers')

orders['unit_w'] = orders['Weight'] / orders['Unit quantity']
unit_weight = orders.groupby('Product ID')['unit_w'].median().to_dict()
fr_clean = fr[(fr['rate'].notna()) & (fr['rate']>0) & (fr['tpt_day_cnt'].notna()) & (fr['tpt_day_cnt']>0)]
fr_lanes = {key: list(zip(g['Carrier'], g['rate'], g['tpt_day_cnt'])) for key, g in fr_clean.groupby(['orig_port_cd','dest_port_cd'])}
compat = ppp.groupby('Product ID')['Plant Code'].apply(list).to_dict()

vmi_restricted_plants = set(vmi['Plant Code'].unique())
vmi_allowed = vmi.groupby('Plant Code')['Customers'].apply(set).to_dict()
def plant_allowed_for_order(plant, customer):
    if plant not in vmi_restricted_plants:
        return True
    return customer in vmi_allowed.get(plant, set())

sku_totals = orders.groupby('Product ID')['Unit quantity'].sum().sort_values()
scope_skus = sku_totals.head(120).index.tolist()
scope_orders = orders[orders['Product ID'].isin(scope_skus)]

# demand needs customer + service level granularity for VMI/CRF corrections
demand = (scope_orders.groupby(['Product ID','Destination Port','Customer','Service Level'])['Unit quantity']
          .sum().reset_index())
demand.columns = ['product','dest','customer','svc','qty']
print("demand rows (customer-level):", len(demand))

def freight_term(rate, weight, service_level):
    if service_level == 'CRF':
        return 0.0
    return rate*weight

var_idx = []
for _, row in demand.iterrows():
    prod, dest, cust, svc, qty = row['product'], row['dest'], row['customer'], row['svc'], row['qty']
    w = unit_weight.get(prod, 0.0)
    for p in compat.get(prod, []):
        if not plant_allowed_for_order(p, cust):
            continue
        lanes = fr_lanes.get((plantports.get(p), dest))
        if not lanes: continue
        for carrier, rate, tpt in lanes:
            var_idx.append((p, prod, carrier, dest, cust, svc, qty, w, rate, tpt))

print("num candidate routes (VMI+CRF corrected):", len(var_idx))
num_vars = len(var_idx)
key_pairs = list(demand[['product','dest','customer','svc']].itertuples(index=False, name=None))
key_index = {k:i for i,k in enumerate(key_pairs)}
demand_idx = demand.set_index(['product','dest','customer','svc'])['qty']

eq_rows, eq_cols = [], []
for j, (p, prod, carr, d, cust, svc, qty, w, rate, tpt) in enumerate(var_idx):
    i = key_index[(prod, d, cust, svc)]
    eq_rows.append(i); eq_cols.append(j)
b_eq = np.array([demand_idx.loc[k] for k in key_pairs])

plants_used = sorted({p for (p,*_r) in var_idx})
plant_index = {p:i for i,p in enumerate(plants_used)}
cap_rows, cap_cols = [], []
for j, (p, prod, carr, d, cust, svc, qty, w, rate, tpt) in enumerate(var_idx):
    cap_rows.append(plant_index[p]); cap_cols.append(j)
H = 150
b_ub = np.array([whcap[p]*H for p in plants_used])

A_eq = coo_matrix((np.ones(num_vars), (eq_rows, eq_cols)), shape=(len(key_pairs), num_vars)).tocsr()
A_ub = coo_matrix((np.ones(num_vars), (cap_rows, cap_cols)), shape=(len(plants_used), num_vars)).tocsr()

c_obj = np.array([whc[p] + freight_term(rate, w, svc) for (p, prod, carr, d, cust, svc, qty, w, rate, tpt) in var_idx])
res = linprog(c_obj, A_ub=A_ub, b_ub=b_ub, A_eq=A_eq, b_eq=b_eq, bounds=[(0,None)]*num_vars, method='highs')
total_cost = sum(c*x for c,x in zip(c_obj, res.x))
avg_tpt = np.average([tpt for (*_r,tpt) in var_idx], weights=res.x)
print("status:", res.status, res.message)
print("VMI+CRF corrected baseline total_cost:", total_cost, "avg_tpt:", avg_tpt)
