import fs from 'node:fs';
import {contentSpec} from '../plugins/microsoft/content/spec.js';
const redirects=['sharepoint.com','sharepoint-df.com','1drv.com','onedrive.com'];
const own=['me','drive'],drive=['drives',{owner:true}],items=[...drive,'items'];
const search={prefix:"search(q='",suffix:"')"};
const files={write:['full','all'],redirects,owner:{path:own,query:{$select:'id'},field:'id',except:['all']},
  routes:[
    {path:own,action:'read',fixed:{$select:'id'}},
    ...[own,drive].map(base=>({path:[...base,'root',search],action:'read',fixed:{$select:'id,name,eTag,size,webUrl,parentReference',$top:'100'}})),
    {path:[...items,{}],action:'read',fixed:{$select:'id,name,size,eTag,file,webUrl,parentReference'}},
    ...['download','replace'].map(action=>({path:[...items,{},'content'],action})),
    {path:[...items,{suffix:':'},{suffix:':'},'content'],action:'create',fixed:{'@microsoft.graph.conflictBehavior':'fail'}},
  ]};
const directory={write:[],routes:[['users'],...[['me'],['users',{}]].flatMap(path=>
  [path,[...path,'manager'],[...path,'directReports']])].map(path=>({path,action:'read',query:['$select','$top','$skiptoken','$filter']}))};
const base='https://isolated.invalid';
export function content({consumer,route,access,read,products,app,json,alternatives}) {
  const dir='plugins/microsoft/';
  json(dir+'content/template.json',fs.readFileSync(dir+'content/blank.pptx').toString('base64'));
  for(const id of ['word','powerpoint','org-explorer']) {
    app.products.push(id);
    const org=id==='org-explorer';
    const routes=org?[route(['/me','/users'],['User.ReadBasic.All'],[])]:products.onedrive.routes;
    products[id]=consumer(id,routes,org?[read('User.ReadBasic.All')]:[access[1],access[0],access[2]],{mapper:org?directory:files,...!org?{preview:{path:'/capabilities',field:'kind',maxBytes:32}}:{}});
    json(dir+'openapi/'+id+'.json',contentSpec(id,base));
  }
  const service='sharepoint-download';
  alternatives.push(service);
  products.sharepoint.download={service,label:'SharePoint File Download',request:['files',{}, {},'content'],
    target:['drives',{},'items',{},'content'],reference:service,redirects};
  const parameters=['drive','item'].map(name=>({name,in:'path',required:true,schema:{type:'string'}}));
  json(dir+'openapi/'+service+'.json',{openapi:'3.0.3',info:{title:'SharePoint file download',version:'1.0.0'},
    servers:[{url:base}],paths:{'/files/{drive}/{item}/content':{get:{operationId:'downloadSharePointFile',parameters,
      summary:'Download a file from a SharePoint library (maximum 25 MiB)',
      responses:{200:{description:'File bytes',content:{'application/octet-stream':{schema:{type:'string',format:'binary'}}}}}}}}});
}
export function processor(id,p,settings) {
  if(settings.mapper) {
    p.dependencies=['microsoft'];
    delete p.dependencyVersions['microsoft-authentication'];
  }
  if(id!=='microsoft') return;
  p.modules=['vendor/xml.js','content/template.json',...['graph','isolated','org','package','powerpoint','service','spec','word'].map(n=>'content/'+n+'.js')];
  return "// @ts-expect-error The content worker is JavaScript.\nexport {default} from './content/isolated.js';\n";
}
