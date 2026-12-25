"""Export model CSVs and write a Power BI project (.pbip) that imports them.

usage: python build_powerbi.py retail.db DATA_FOLDER PROJECT_FOLDER
Open PROJECT_FOLDER/Retail.pbip in Power BI Desktop and press Refresh.
"""
import csv, json, sqlite3, sys, uuid
from pathlib import Path

db, data, out = sys.argv[1], Path(sys.argv[2]), Path(sys.argv[3])
con = sqlite3.connect(db)
data.mkdir(parents=True, exist_ok=True)

TABLES = {
    'Sales': ("SELECT invoice, stock_code, quantity, revenue, DATE(invoice_date) AS order_date, month, customer_id, country, is_return FROM sales",
              ['string', 'string', 'int64', 'double', 'dateTime', 'dateTime', 'int64', 'string', 'int64']),
    'Customers': ("SELECT customer_id, recency_days, orders, net_revenue, status, segment FROM customers",
                  ['int64', 'int64', 'int64', 'double', 'string', 'string']),
    'Products': ("SELECT stock_code, product FROM products", ['string', 'string']),
    'Retention': ("SELECT cohort, months_since, active, retention_pct / 100.0 AS retention FROM cohort_retention",
                  ['dateTime', 'int64', 'int64', 'double']),
}
MTYPE = {'string': 'type text', 'int64': 'Int64.Type', 'double': 'type number', 'dateTime': 'type date'}
MEASURES = {
    'Net Revenue': ('SUM(Sales[revenue])', '£#,0'),
    'Orders': ('CALCULATE(DISTINCTCOUNT(Sales[invoice]), Sales[is_return] = 0)', '#,0'),
    'Average Order Value': ('DIVIDE([Net Revenue], [Orders])', '£#,0.00'),
    'Returns': ('-CALCULATE([Net Revenue], Sales[is_return] = 1)', '£#,0'),
    'Customers': ('COUNTROWS(Customers)', '#,0'),
    'Repeat Rate': ('DIVIDE(CALCULATE([Customers], Customers[orders] > 1), [Customers])', '0.0%'),
    'Churn Rate': ('DIVIDE(CALCULATE([Customers], Customers[status] = "Churned"), [Customers])', '0.0%'),
    'Customer Revenue': ('SUM(Customers[net_revenue])', '£#,0'),
    'Retention': ('DIVIDE(SUM(Retention[active]), SUMX(VALUES(Retention[cohort]), CALCULATE(SUM(Retention[active]), Retention[months_since] = 0)))', '0%'),
}

tables = []
for name, (query, types) in TABLES.items():
    cur = con.execute(query)
    cols = [d[0] for d in cur.description]
    with open(data / f'{name}.csv', 'w', newline='', encoding='utf-8') as f:
        w = csv.writer(f)
        w.writerow(cols)
        w.writerows(cur)
    casts = ', '.join(f'{{"{c}", {MTYPE[t]}}}' for c, t in zip(cols, types))
    m = ['let',
         f'    Source = Csv.Document(File.Contents(DataFolder & "\\{name}.csv"), [Delimiter=",", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),',
         '    Headers = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),',
         f'    Typed = Table.TransformColumnTypes(Headers, {{{casts}}}, "en-US")',
         'in', '    Typed']
    table = {'name': name,
             'columns': [{'name': c, 'dataType': t, 'sourceColumn': c, 'summarizeBy': 'none',
                          **({'formatString': 'MMM yyyy'} if t == 'dateTime' else {})} for c, t in zip(cols, types)],
             'partitions': [{'name': name, 'mode': 'import', 'source': {'type': 'm', 'expression': m}}]}
    if name == 'Sales':
        table['measures'] = [{'name': k, 'expression': e, 'formatString': f} for k, (e, f) in MEASURES.items()]
    tables.append(table)

rel = lambda a, b, k: {'name': a + b, 'fromTable': a, 'fromColumn': k, 'toTable': b, 'toColumn': k}
model = {'compatibilityLevel': 1567, 'model': {
    'culture': 'en-US', 'defaultPowerBIDataSourceVersion': 'powerBI_V3', 'tables': tables,
    'relationships': [rel('Sales', 'Customers', 'customer_id'), rel('Sales', 'Products', 'stock_code')],
    'expressions': [{'name': 'DataFolder', 'kind': 'm', 'expression':
                     f'"{data}" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]'}],
    'annotations': [{'name': '__PBI_TimeIntelligenceEnabled', 'value': '0'}]}}

# ---------- report ----------
def lit(v):
    return {'expr': {'Literal': {'Value': v}}}

def field(ref, alias):
    table, prop = ref.split('.', 1)
    kind = 'Measure' if prop in MEASURES else 'Column'
    return {kind: {'Expression': {'SourceRef': {'Source': alias[table]}}, 'Property': prop},
            'Name': ref, 'NativeReferenceName': prop}

def visual(kind, pos, title, roles, top=None, sort=None):
    x, y, w, h = pos
    refs = [r for rs in roles.values() for r in rs]
    names = {r.split('.')[0] for r in refs} | ({'Sales'} if sort else set())
    alias = {t: t[0].lower() for t in names}
    source = [{'Name': a, 'Entity': t, 'Type': 0} for t, a in alias.items()]
    query = {'Version': 2, 'From': source, 'Select': [field(r, alias) for r in refs]}
    if sort:
        expr = field(sort, alias); expr.pop('Name'); expr.pop('NativeReferenceName')
        query['OrderBy'] = [{'Direction': 2, 'Expression': expr}]
    single = {'visualType': kind, 'projections': {k: [{'queryRef': r, 'active': True} for r in v] for k, v in roles.items()},
              'prototypeQuery': query, 'drillFilterOtherVisuals': True,
              'vcObjects': {'title': [{'properties': {'show': lit('true' if title else 'false'), 'text': lit("'" + title + "'"),
                                       'fontSize': lit('12D'), 'bold': lit('true'),
                                       'fontColor': {'solid': {'color': lit("'#222222'")}}}}]}}
    if kind == 'card':
        single['objects'] = {'categoryLabels': [{'properties': {'show': lit('false')}}]}
    if kind == 'pivotTable':
        single['objects'] = {'subTotals': [{'properties': {'rowSubtotals': lit('false'), 'columnSubtotals': lit('false')}}]}
    filters = []
    if top:
        column, by = top
        t, c = column.split('.')
        col = lambda s: {'Column': {'Expression': {'SourceRef': {'Source': s}}, 'Property': c}}
        sub = {'Version': 2, 'From': [{'Name': 'x', 'Entity': t, 'Type': 0}, {'Name': 's', 'Entity': 'Sales', 'Type': 0}],
               'Select': [{**col('x'), 'Name': 'field'}],
               'OrderBy': [{'Direction': 2, 'Expression': {'Measure': {'Expression': {'SourceRef': {'Source': 's'}}, 'Property': by}}}],
               'Top': 10}
        filters = [{'name': 'Filter' + uuid.uuid4().hex[:16], 'type': 'TopN',
                    'expression': {'Column': {'Expression': {'SourceRef': {'Entity': t}}, 'Property': c}},
                    'filter': {'Version': 2,
                               'From': [{'Name': 'sub', 'Expression': {'Subquery': {'Query': sub}}, 'Type': 2},
                                        {'Name': 'x', 'Entity': t, 'Type': 0}],
                               'Where': [{'Condition': {'In': {'Expressions': [col('x')], 'Table': {'SourceRef': {'Source': 'sub'}}}}}]}}]
    config = {'name': uuid.uuid4().hex[:20], 'layouts': [{'id': 0, 'position': {'x': x, 'y': y, 'width': w, 'height': h, 'z': 0}}],
              'singleVisual': single}
    return {'x': x, 'y': y, 'z': 0, 'width': w, 'height': h, 'config': json.dumps(config), 'filters': json.dumps(filters)}

def card(i, measure, label):
    return visual('card', (10 + i * 254, 10, 244, 120), label, {'Values': ['Sales.' + measure]})

pages = {
    'Performance': [
        card(0, 'Net Revenue', 'Net revenue'), card(1, 'Orders', 'Orders'), card(2, 'Average Order Value', 'Average order value'),
        card(3, 'Returns', 'Returns'), card(4, 'Customers', 'Identified customers'),
        visual('columnChart', (10, 140, 1260, 280), 'Net revenue by month (December 2011 is partial)',
               {'Category': ['Sales.month'], 'Y': ['Sales.Net Revenue']}),
        visual('clusteredBarChart', (10, 430, 625, 280), 'Top 10 products by net revenue',
               {'Category': ['Products.product'], 'Y': ['Sales.Net Revenue']}, top=('Products.product', 'Net Revenue'), sort='Sales.Net Revenue'),
        visual('clusteredBarChart', (645, 430, 625, 280), 'Top 10 countries by net revenue',
               {'Category': ['Sales.country'], 'Y': ['Sales.Net Revenue']}, top=('Sales.country', 'Net Revenue'), sort='Sales.Net Revenue'),
    ],
    'Customers and retention': [
        card(0, 'Customers', 'Identified customers'), card(1, 'Repeat Rate', 'Repeat customer rate'),
        card(2, 'Churn Rate', 'Churn rate (90 days)'), card(3, 'Customer Revenue', 'Customer revenue'),
        visual('clusteredBarChart', (10, 140, 420, 270), 'Customers by segment',
               {'Category': ['Customers.segment'], 'Y': ['Sales.Customers']}, sort='Sales.Customers'),
        visual('clusteredBarChart', (440, 140, 420, 270), 'Revenue by segment',
               {'Category': ['Customers.segment'], 'Y': ['Sales.Customer Revenue']}, sort='Sales.Customer Revenue'),
        visual('donutChart', (870, 140, 400, 270), 'Active and churned customers',
               {'Category': ['Customers.status'], 'Y': ['Sales.Customers']}),
        visual('pivotTable', (10, 420, 1260, 290), 'Retention by cohort and months since first order',
               {'Rows': ['Retention.cohort'], 'Columns': ['Retention.months_since'], 'Values': ['Sales.Retention']}),
    ],
}
report = {'config': json.dumps({'version': '5.43', 'themeCollection': {}, 'activeSectionIndex': 0}), 'layoutOptimization': 0,
          'sections': [{'name': uuid.uuid4().hex[:20], 'displayName': n, 'ordinal': i, 'width': 1280, 'height': 720,
                        'displayOption': 1, 'config': '{}', 'filters': '[]', 'visualContainers': v}
                       for i, (n, v) in enumerate(pages.items())]}

def write(path, obj):
    p = out / path
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(obj, indent=1), encoding='utf-8')

write('Retail.pbip', {'version': '1.0', 'artifacts': [{'report': {'path': 'Retail.Report'}}], 'settings': {}})
write('Retail.Report/definition.pbir', {'version': '1.0', 'datasetReference': {'byPath': {'path': '../Retail.SemanticModel'}}})
write('Retail.Report/report.json', report)
write('Retail.SemanticModel/definition.pbism', {'version': '1.0', 'settings': {}})
write('Retail.SemanticModel/model.bim', model)
