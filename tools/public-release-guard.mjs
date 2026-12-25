#!/usr/bin/env node
// Public-only release gate. No network requests or automatic approvals.
import { spawnSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';

function git(args, options={}) {
  const r=spawnSync('git',args,{maxBuffer:64*1024*1024, ...options});
  if (r.error || r.status!==0) throw new Error(`git ${args[0]} failed`);
  return r.stdout;
}
const root=git(['rev-parse','--show-toplevel'],{encoding:'utf8'}).trim();
process.chdir(root);
const manifest='public-allowlist.json';
const allowedModes=new Set(['100644','100755']);
const zero=/^0{40,64}$/;
const denied = p => {
  const n=p.toLowerCase();
  if (n.startsWith('inbox/')&&n!=='inbox/.gitkeep')return true;
  if (n.startsWith('matters/')&&!n.startsWith('matters/_template/'))return true;
  if (/^(?:private|gemini-gems|node_modules|tools\/test\/_tmp)(?:\/|$)/.test(n))return true;
  if (/^knowledge\/(?:company-profile\.md|company-profile\.private\.md|redaction-terms\.txt|redaction-terms\.private\.txt)$/.test(n))return true;
  if (/(?:^|\/)(?:\.env(?:\.|$)|\.git(?:\/|$)|\.ssh(?:\/|$)|\.aws(?:\/|$)|node_modules(?:\/|$)|[^/]*\.(?:pem|key|pfx|p12)$)/.test(n))return true;
  if (n.split('/').some(x=>['','.','..'].includes(x)) || /[\\\r\n\t]/.test(n))return true;
  return false;
};
function entries(commit) {
  const buf=commit?git(['ls-tree','-rz',commit]):git(['ls-files','--stage','-z']);
  return buf.toString('utf8').split('\0').filter(Boolean).map(line=>{
    const i=line.indexOf('\t');if(i<0)throw new Error('Unparseable Git entry');
    const [mode,second,third]=line.slice(0,i).split(' ');
    if(!commit && third!=='0')throw new Error('Unresolved index stage');
    return {mode,oid:commit?third:second,file:line.slice(i+1)};
  });
}
function check(commit) {
  const e=entries(commit);
  const byName=new Map(e.map(x=>[x.file,x]));
  if(byName.size!==e.length)throw new Error('Duplicate paths');
  const m=byName.get(manifest);
  if(!m||!allowedModes.has(m.mode))throw new Error('Missing staged public allowlist; do not publish');
  const approved=JSON.parse(git(['cat-file','blob',m.oid]).toString('utf8'));
  if(approved.version!==1||!Array.isArray(approved.files))throw new Error('Invalid allowlist');
  const map=new Map();
  for (const a of approved.files) {
    if(typeof a.path!=='string'||a.path===manifest||denied(a.path)||!(/^[a-f0-9]{64}$/.test(a.sha256))||map.has(a.path))throw new Error('Invalid/denied allowlist entry');
    map.set(a.path,a.sha256);
  }
  const errors=[];
  for(const f of e) {
    if(!allowedModes.has(f.mode)||denied(f.file)){errors.push(`Blocked path or mode: ${f.file}`);continue;}
    if(f.file===manifest)continue;
    const wanted=map.get(f.file);
    if(!wanted){errors.push(`Not approved: ${f.file}`);continue;}
    const hash=createHash('sha256').update(git(['cat-file','blob',f.oid])).digest('hex');
    if(hash!==wanted)errors.push(`Changed without explicit review: ${f.file}`);
  }
  for(const name of map.keys())if(!byName.has(name))errors.push(`Approved file missing: ${name}`);
  if(errors.length)throw new Error(errors.join('\n'));
  console.log(`PUBLIC RELEASE PASS — ${e.length} paths (${commit?commit.slice(0,12):'staged index'})`);
}
function pushes() {
  const payload=fs.readFileSync(0,'utf8').trim();
  if(!payload)throw new Error('No Git pre-push ref input; use the staged check instead');
  const commits=new Set();
  for(const line of payload.split(/\r?\n/)) {
    const [localRef,localSha,remoteRef,remoteSha]=line.split(/\s+/);
    if(!localRef||!remoteRef||!(/^[a-f0-9]{40,64}$/.test(localSha??''))||!(/^[a-f0-9]{40,64}$/.test(remoteSha??'')))throw new Error('Invalid pre-push input');
    if(zero.test(localSha))throw new Error('Ref deletion blocked by this release gate');
    if(!localRef.startsWith('refs/heads/')||!remoteRef.startsWith('refs/heads/'))throw new Error('Only reviewed branch pushes are permitted');
    if(!zero.test(remoteSha)){
      const anc=spawnSync('git',['merge-base','--is-ancestor',remoteSha,localSha]);
      if(anc.status!==0)throw new Error('Non-fast-forward or unknown remote blocked; fetch and review, do not force-push');
    }
    const args=['rev-list',localSha];if(!zero.test(remoteSha))args.push('^'+remoteSha);
    for(const c of git(args,{encoding:'utf8'}).trim().split('\n').filter(Boolean))commits.add(c);
    commits.add(localSha); // even if no new commit, inspect the destination tree
  }
  for(const c of commits)check(c);
}
try {
  if(process.argv[2]==='--pre-push') pushes();
  else if(process.argv[2]==='--commit' && /^[a-f0-9]{40,64}$/.test(process.argv[3]??''))check(process.argv[3]);
  else if(process.argv.length===2)check();
  else throw new Error('Usage: public-release-guard.mjs [--pre-push | --commit SHA]');
} catch(e) {
  console.error('PUBLIC RELEASE BLOCKED:\n'+e.message);
  process.exitCode=1;
}
