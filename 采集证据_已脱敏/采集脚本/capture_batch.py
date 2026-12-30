from pathlib import Path
import subprocess,json,base64,sys
w=Path('/mnt/agents/output/路线B_补采52工作')
start=int(sys.argv[1]); end=int(sys.argv[2])
samples=json.loads((w/'第二轮候选60条.json').read_text(encoding='utf-8'))[start:end]
js=f'''async page => {{
  const samples = {json.dumps(samples,ensure_ascii=False)};
  const output = [];
  for (const s of samples) {{
    const result = {{audit_id:s.review_id,sample_id:s.review_id,aweme_id:s.aweme_id,frames:[],error:null,title:'',final_url:''}};
    try {{
      await page.goto('https://www.iesdouyin.com/share/video/'+s.aweme_id+'/',{{waitUntil:'domcontentloaded',timeout:20000}});
      await page.waitForSelector('video',{{state:'attached',timeout:7000}});
      await page.waitForTimeout(600);
      result.title=await page.title(); result.final_url=page.url();
      await page.locator('video').evaluateAll(vs=>vs.forEach(v=>{{v.muted=true;v.play().catch(()=>{{}});}}));
      await page.waitForFunction(()=>[...document.querySelectorAll('video')].some(v=>v.videoWidth>0&&v.readyState>=2),{{timeout:7000}});
      const handle=await page.evaluateHandle(()=>[...document.querySelectorAll('video')].sort((a,b)=>b.videoWidth*b.videoHeight-a.videoWidth*a.videoHeight)[0]);
      const video=handle.asElement();
      for (const fraction of [0.2,0.65]) {{
        const data=await video.evaluate(async (v,f)=>{{
          v.pause();
          const duration=Number.isFinite(v.duration)&&v.duration>0?v.duration:4;
          const target=Math.max(0,Math.min(duration-0.05,duration*f));
          await new Promise(resolve=>{{
            let done=false; const finish=()=>{{if(done)return;done=true;v.removeEventListener('seeked',finish);resolve();}};
            v.addEventListener('seeked',finish); v.currentTime=target; setTimeout(finish,600);
          }});
          await new Promise(r=>setTimeout(r,80));
          const canvas=document.createElement('canvas'); canvas.width=v.videoWidth; canvas.height=v.videoHeight;
          canvas.getContext('2d').drawImage(v,0,0);
          return canvas.toDataURL('image/jpeg',0.72);
        }},fraction);
        result.frames.push(data);
      }}
    }} catch(e) {{ result.error=String(e).slice(0,300); }}
    output.push(result);
  }}
  return output;
}}'''
script=w/f'capture_{start+1:02d}_{end:02d}.js'
script.write_text(js,encoding='utf-8')
proc=subprocess.run(['playwright-cli','--raw','run-code','--filename='+str(script)],capture_output=True,text=True,timeout=170)
(w/f'capture_{start+1:02d}_{end:02d}.stdout').write_text(proc.stdout,encoding='utf-8')
(w/f'capture_{start+1:02d}_{end:02d}.stderr').write_text(proc.stderr,encoding='utf-8')
if proc.returncode:
    raise SystemExit(f'浏览器批次失败：{proc.stderr[-500:]}')
results=json.loads(proc.stdout)
summary=[]
for result in results:
    folder=w/'画面'
    folder.mkdir(exist_ok=True)
    paths=[]
    for i,data in enumerate(result['frames'],1):
        path=folder/f"{result['audit_id']}_{result['sample_id']}_frame{i}.jpg"
        path.write_bytes(base64.b64decode(data.split(',',1)[1])); paths.append(str(path))
    result['frame_paths']=paths
    result.pop('frames',None)
    summary.append(result)
(w/f'结果_{start+1:02d}_{end:02d}.json').write_text(json.dumps(summary,ensure_ascii=False,indent=2),encoding='utf-8')
print('完成',len(summary),'条；成功',sum(bool(x['frame_paths']) for x in summary),'条；失败',sum(not bool(x['frame_paths']) for x in summary))
for x in summary:
    print(x['audit_id'],x['sample_id'],'画面'+str(len(x['frame_paths'])),x['title'][:70],x['error'] or '')
