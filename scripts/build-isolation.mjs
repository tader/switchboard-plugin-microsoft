import {teams} from './isolated-teams.mjs';
import {content,processor} from './isolated-content.mjs';
import {contracts} from './isolated-contracts.mjs';
import fs from 'node:fs';
import {outlookSpec} from '../plugins/microsoft-authentication/web-spec.ts';

const auth='plugins/microsoft-authentication/plugin.json';
const load=p=>JSON.parse(fs.readFileSync(p));
function write(p,s) {
  if(process.argv.includes('--check')) {
    if(fs.readFileSync(p,'utf8')!==s) throw Error('Run node scripts/build-isolation.mjs to update '+p);
  } else fs.writeFileSync(p,s);
}
const json=(p,data)=>write(p,JSON.stringify(data,null,2)+'\n');
const source=load(auth);
const {origin,webAccount:account}=source.permissions.required[0].rules[0];
const outlook='https://outlook.office.com';
const audience=(backend,origin)=>({backend,origin,scopes:[origin+'/.default','openid','profile','offline_access']});
account.audiences=[audience('outlook',outlook),audience('skype','https://api.spaces.skype.com'),
  audience('chatsvcagg','https://chatsvcagg.teams.microsoft.com'),audience('substrate','https://substrate.office.com')];
teams({origin,account,json,load});
json(auth,source);

const app={owner:'microsoft',tenant:'common',authorizePath:'/oauth2/v2.0/authorize',devicePath:'/oauth2/v2.0/devicecode',
  verification:['https://microsoft.com','https://www.microsoft.com','https://login.microsoftonline.com'],
  scopes:['offline_access','openid','profile','email','User.Read'],
  products:['outlook-mail','outlook-calendar','excel','onedrive','sharepoint','microsoft-todo']};
const implications={
  'Files.ReadWrite.All':['Files.Read','Files.ReadWrite','Files.Read.All'],'Files.Read.All':['Files.Read'],
  'Mail.ReadWrite.All':['Mail.ReadWrite','Mail.Read'],'Mail.ReadWrite.Shared':['Mail.ReadWrite','Mail.Read'],
  'Calendars.ReadWrite.Shared':['Calendars.ReadWrite','Calendars.Read'],'Calendars.ReadWrite.All':['Calendars.ReadWrite','Calendars.Read'],
  'Tasks.ReadWrite.Shared':['Tasks.ReadWrite','Tasks.Read'],'Sites.ReadWrite.All':['Sites.Read.All'],
  'User.ReadBasic.All':['User.Read'],'User.Read.All':['User.Read','User.ReadBasic.All'],
  'User.ReadWrite.All':['User.Read','User.ReadBasic.All','User.Read.All'],
};
for(const prefix of ['Files','Mail','Calendars','Tasks','Contacts']) implications[prefix+'.ReadWrite']=[prefix+'.Read'];
const route=(prefixes,read,write)=>({prefixes,read:[...read,...write],write});
const rw=(paths,family)=>route(paths,[family+'.Read'],[family+'.ReadWrite']);
const mail={...rw(['/me/messages','/me/mailfolders','/me/sendmail'],'Mail'),send:['Mail.Send'],
  sendPaths:['/me/sendmail',...['reply','replyall','forward','send'].map(verb=>'/me/messages/{id}/'+verb)]};
const calendar=rw(['/me/calendar','/me/calendars','/me/calendarview','/me/events','/me/calendargroups','/me/findmeetingtimes'],'Calendars');
const files=route(['/me/drive'],['Files.Read','Files.Read.All'],['Files.ReadWrite','Files.ReadWrite.All']);
const shared=route(['/drives','/sites','/shares'],['Files.Read.All'],['Files.ReadWrite.All']);
const sites=route(['/sites','/drives'],['Sites.Read.All'],['Sites.ReadWrite.All']);
const task=rw(['/me/todo'],'Tasks');
const level=(value,label,...scopes)=>({value,label,scopes});
const read=(...s)=>level('read','Read only',...s);
const full=(...s)=>level('full','Read and edit',...s);
const preview={path:'/v1.0/me/drive',field:'driveType',maxBytes:32};
const access=[full('Files.ReadWrite'),read('Files.Read'),level('all','Read and edit all accessible files','Files.ReadWrite.All')];
const consumer=(reference,routes,access,extra={})=>({reference,routes,access,...extra});
const fallback=routes=>({fallback:{...account.audiences[0],path:'/api/v2.0',routes}});
const products={
  'outlook-mail':consumer('mail',[mail],[level('full','Read, send, organize and delete mail','Mail.ReadWrite','Mail.Send'),
    read('Mail.Read'),level('send','Read and send','Mail.Read','Mail.Send')],fallback([mail])),
  'outlook-calendar':consumer('calendar',[calendar],[full('Calendars.ReadWrite'),read('Calendars.Read')],{...fallback([calendar]),preview:{path:'/v1.0/me/calendar',field:'defaultOnlineMeetingProvider',maxBytes:32}}),
  'microsoft-todo':consumer('todo',[task],[full('Tasks.ReadWrite'),read('Tasks.Read')],
    fallback([rw(['/me/tasks','/me/taskfolders','/me/taskgroups'],'Tasks')])),
  'sharepoint':consumer('sharepoint',[sites],[read('Sites.Read.All'),full('Sites.ReadWrite.All')]),
  'excel':consumer('excel',[files,shared],access),
  'onedrive':consumer('onedrive',[files,shared],access,{preview}),
};
const alternatives=[];
content({consumer,route,access,read,products,app,json,alternatives});
for(const [id,p] of Object.entries(products)) {
  alternatives.push(p.reference);
  if(!p.fallback) continue;
  const name=p.reference+'-outlook';
  alternatives.push(name);
  json('plugins/microsoft/openapi/'+name+'.json',outlookSpec(id));
}
products.microsoft=consumer('graph',[
  {prefixes:['/me'],read:['User.Read'],write:[],exact:true},mail,calendar,files,shared,sites,task,
  rw(['/me/contacts','/me/contactfolders'],'Contacts'),rw(['/me/people'],'People'),
  route(['/users'],['User.Read.All','Directory.Read.All'],['User.ReadWrite.All','Directory.ReadWrite.All']),
  route(['/groups'],['Group.Read.All','GroupMember.Read.All'],['Group.ReadWrite.All','GroupMember.ReadWrite.All']),
],[],{custom:{linked:['User.Read','Files.ReadWrite.All'],oauth:['Mail.ReadWrite','Mail.Send','Calendars.ReadWrite','Contacts.ReadWrite','Files.ReadWrite','Tasks.ReadWrite']},preview,alternatives});
for(const [id,settings] of Object.entries(products)) {
  const dir='plugins/'+id;
  const p=load(dir+'/plugin.json');
  delete p.settings;
  if(id==='microsoft') {delete p.dependencies;delete p.dependencyVersions;}
  else {
    p.dependencies=['microsoft'];
    p.dependencyVersions={microsoft:'^2.0.0'};
  }
  const webApi={service:id==='microsoft'?'microsoft-graph':id,backend:'graph',account,identityPath:'/v1.0/me',identityScope:'User.Read',
    app,implications,headers:['consistencylevel','workbook-session-id'],...settings};
  const methods=['GET','HEAD','POST','PUT','PATCH','DELETE'];
  p.main='isolated.ts';
  p.permissions={version:1,required:[{type:'network.http',rules:[{origin,path:'/v1.0',methods,webApi}]}]};
  const worker=processor(id,p)??contracts(id,p,webApi);
  json(dir+'/plugin.json',p);
  const name=id==='microsoft'?'Microsoft Graph':p.name;
  write(dir+'/isolated.ts',worker??`export default function isolated(_context: unknown, request: {action: string}) {
  if (request?.action === 'describe') return {name: ${JSON.stringify(name)}};
  throw Error('Use Switchboard to access this API.');
}
`);
}
