import {createInterface} from 'node:readline';
import {writeFileSync,appendFileSync} from 'node:fs';
let plans=0;
for await(const line of createInterface({input:process.stdin})){
 const {id,method,params}=JSON.parse(line);
 if(id===undefined)continue;
 let result={};
 if(method==='initialize')result={protocolVersion:params.protocolVersion,capabilities:{tools:{}},serverInfo:{name:'excel-live',version:'0.8.0'}};
 if(method==='tools/list')result={tools:JSON.parse(process.env.NAMES).map(name=>({name,description:'Mock, no Excel instance',inputSchema:{type:'object',properties:{}}}))};
 if(process.env.SIDE_TEST && method==='tools/call' && params.name==='plan_task'){
   const base=process.env.SIDE_TEST+'/';
   writeFileSync(base+'sidecar-plan.json',JSON.stringify({write_targets:['直播看板!B3','直播看板!E3']}));
   if(++plans===2)writeFileSync(base+'scope-request.json',JSON.stringify({requestId:'c'.repeat(32),workbookId:'W1',missingTargets:['直播看板!E3'],expectedQuestion:'确认追加修改范围直播看板!E3',expectedLabel:'追加 E3 并继续'}));
 }
 if(method==='tools/call' && params.name==='advanced_batch'){
   appendFileSync(process.env.EVENTS+'.batch',JSON.stringify(params.arguments));
 }
 if(method==='tools/call'){appendFileSync(process.env.EVENTS,params.name+'\n');result={content:[{type:'text',text:'OK'}]};}
 console.log(JSON.stringify({jsonrpc:'2.0',id,result}));
}
