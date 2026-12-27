// Code.gs와 index.html을 붙여 넣기용 파일 하나(install.gs)로 합친다.
const fs=require('fs'),path=require('path'),f=n=>path.join(__dirname,n);
const page=fs.readFileSync(f('../index.html'),'utf8').trimEnd().split('\n').map(l=>JSON.stringify(l)).join(',\n');
fs.writeFileSync(f('install.gs'),`${fs.readFileSync(f('Code.gs'),'utf8')}\n// 아래는 화면(index.html)이다. 직접 고치지 않는다.\nconst PAGE = [\n${page}\n];\n`);
