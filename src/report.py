from pathlib import Path
import json
base='https://developer.microsoft.com/json-schemas/fabric/item/'
bi=Path('bi')
report=bi/'Northline.Report'
definition=report/'definition'
def write(path,schema,**props):
    path.parent.mkdir(parents=True,exist_ok=True)
    path.write_text(json.dumps({'$schema':(base+schema).replace('item/pbipProperties','pbip/pbipProperties')+'/schema.json',**props},indent=2))
write(bi/'Northline.pbip','pbipProperties/1.0.0',version='1.0',artifacts=[{'report':{'path':report.name}}],settings={'enableAutoRecovery':True})
write(bi/'Northline.SemanticModel/definition.pbism','semanticModel/definitionProperties/1.0.0',version='1.0',settings={})
write(report/'definition.pbir','report/definitionProperties/2.0.0',version='4.0',datasetReference={'byPath':{'path':'../Northline.SemanticModel'}})
def part(file,kind,**props):
    write(definition/file,'report/definition/'+kind,**props)
part('version.json','versionMetadata/1.0.0',version='2.0.0')
part('report.json','report/2.1.0',themeCollection={'baseTheme':{'name':'CY24SU06','reportVersionAtImport':'5.55','type':'SharedResources'}})
pages=['ec140000000000000001','ec140000000000000002']
part('pages/pages.json','pagesMetadata/1.0.0',pageOrder=pages,activePageName=pages[0])
def lit(value):return {'expr':{'Literal':{'Value':value}}}
def color(v):return {'solid':{'color':lit("'"+v+"'")}}
def field(k):
    t={'Month':'Period','Region':'Customer','Category':'Product'}.get(k,'Sales')
    return {'field':{'Measure' if t=='Sales' else 'Column':{'Expression':{'SourceRef':{'Entity':t}},'Property':k}},'queryRef':t+'.'+k,'nativeQueryRef':k}
def visual(i,kind,title,x,y,w,h,**roles):
    name=f'ab{page:02}{i:016}'
    query={'queryState':{role:{'projections':[field(k) for k in keys]} for role,keys in roles.items()}}
    if roles.get('Category')==['Month']:
        query['sortDefinition']={'sort':[{'field':field('Month')['field'],'direction':'Ascending'}]}
    props={'title':[{'properties':{'show':lit('true'),'text':lit("'"+title+"'"),'fontColor':color('#FFFFFF'),'background':color('#153550' if i>2 else '#096B70'),'fontSize':lit('13D')}}],
           'background':[{'properties':{'show':lit('true'),'color':color('#FFFFFF'),'transparency':lit('0D')}}]}
    visualProps={}
    if kind=='card':
        visualProps={'labels':[{'properties':{'fontSize':lit('24D'),'labelDisplayUnits':lit('1D')}}],'categoryLabels':[{'properties':{'show':lit('false')}}]}
    if kind=='slicer':
        visualProps={'header':[{'properties':{'show':lit('false')}}]}
    if kind=='lineChart':
        visualProps={'valueAxis':[{'properties':{'showAxisTitle':lit('false')}}],'categoryAxis':[{'properties':{'showAxisTitle':lit('false')}}]}
    part(f'pages/{pages[page]}/visuals/{name}/visual.json','visualContainer/2.1.0',name=name,position=dict(x=x,y=y,width=w,height=h,z=i*1000,tabOrder=i*1000),visual=dict(visualType=kind,objects=visualProps,query=query,visualContainerObjects=props,drillFilterOtherVisuals=True))
for page,title in enumerate(['01   Revenue and profitability   |   INR','02   Customers and retention']):
    part(f'pages/{pages[page]}/page.json','page/2.0.0',name=pages[page],displayName=title,displayOption='FitToPage',width=1280,height=720,objects={'background':[{'properties':{'color':color('#ECF2F6'),'transparency':lit('0D')}}]})
    for i,k in enumerate(['Region','Category']):
        visual(i+1,'slicer',k,20,20+i*340,210,330,Values=[k])
    if page==0:
        for i,k in enumerate(['Revenue','Profit','Margin','Orders']):
            visual(i+3,'card',k,246+i*256,20,246,120,Values=[k])
        visual(7,'lineChart','Monthly revenue and gross profit  /  INR',246,154,660,265,Category=['Month'],Y=['Revenue','Profit'])
        visual(8,'clusteredBarChart','Profit by category',920,154,340,265,Category=['Category'],Y=['Profit'])
        visual(9,'columnChart','Revenue growth vs previous month',246,434,1014,266,Category=['Month'],Y=['Growth'])
    else:
        visual(3,'lineChart','Active and returning buyers',246,20,1014,254,Category=['Month'],Y=['Buyers','Retained'])
        visual(4,'columnChart','Share of prior buyers retained',246,288,1014,200,Category=['Month'],Y=['Retention'])
        visual(5,'tableEx','Monthly detail   /   INR',246,502,1014,198,Values=['Month','Revenue','Profit','Orders','Buyers','Retained','Margin','Growth','Retention'])
