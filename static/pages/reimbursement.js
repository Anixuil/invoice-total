// Each factory owns its DOM, files and task state for one route instance.
export function createPage(context) {
  const { root, state } = context;
  const byId = id => root.querySelector(`#${CSS.escape(id)}`);
  const { fetch, XMLHttpRequest, setTimeout, clearTimeout } = context;
  function mount() {
    const input=root.querySelector('#file'),zone=root.querySelector('#drop'),name=root.querySelector('#name'),button=root.querySelector('#generate'),buttonLabel=root.querySelector('#generateLabel'),status=root.querySelector('#status'),result=root.querySelector('#result'),progressBox=root.querySelector('#progress'),progressStage=root.querySelector('#progressStage'),progressPercent=root.querySelector('#progressPercent'),progressBar=root.querySelector('#progressBar'),progressDetail=root.querySelector('#progressDetail');
      let selected,busy=false;
      const isImage = () => selected && /\.(png|jpe?g)$/i.test(selected.name);
      const review = setupReview(context, byId, setLoading);
    
      function setProgress(stage,percent,detail,progressState=''){
        state.progress = { stage, percent, detail, state: progressState };
        const value=context.motion.progress(progressBar,percent);
        progressBox.hidden=false;
        progressBox.className=`job-progress${progressState==='error'?' is-error':''}`;
        progressStage.textContent=stage||'处理中';
        progressPercent.textContent=value===null?'处理中':`${value}%`;
        progressDetail.textContent=detail||'';

      }
    
      function setLoading(active){
        busy=active;
        button.disabled=active||!selected;
        input.disabled=active;
        zone.setAttribute('aria-disabled',String(active));
        button.classList.toggle('is-loading',active);
        button.setAttribute('aria-busy',String(active));
        buttonLabel.textContent=active?(isImage()?'正在处理':'正在生成'):(isImage()?'识别截图':'生成 PDF');
      }
    
      function set(file){
        if(!file||busy)return;
        if(!/\.(docx|png|jpe?g)$/i.test(file.name) || file.size > 50 * 1024 * 1024){
          status.textContent='请选择 50 MB 以内的 DOCX、PNG 或 JPEG 文件。';
          status.className='status error';
          return;
        }
        context.downloads.clear();
        selected=file;
        review.reset();
        setLoading(false);
        name.textContent=file.name;
        button.disabled=false;
        status.textContent='';
        status.className='status';
        result.hidden=true;
        progressBox.hidden=true;
      }
    
      function uploadJob(data){
        return new Promise((resolve,reject)=>{
          const request=new XMLHttpRequest();
          request.open('POST','/api/reimbursement/jobs');
          request.responseType='json';
          request.upload.addEventListener('progress',event=>{
            const percent=event.lengthComputable?Math.round(event.loaded/event.total*10):null;
            const total=event.lengthComputable?event.total:selected.size;
            setProgress('上传报销信息',percent,`已上传 ${formatBytes(event.loaded)} / ${formatBytes(total)}`);
          });
          request.addEventListener('load',()=>{
            const body=request.response||{};
            if(request.status>=200&&request.status<300)resolve(body);
            else reject(new Error(body.detail||request.statusText||'上传失败'));
          });
          request.addEventListener('error',()=>reject(new Error('网络连接中断，上传未完成')));
          request.send(data);
        });
      }
    
      async function waitForJob(jobId){
        while(true){
          const response=await fetch(`/api/reimbursement/jobs/${jobId}`,{cache:'no-store'});
          const body=await response.json().catch(()=>({}));
          if(!response.ok)throw new Error(body.detail||'无法读取生成进度');
          setProgress(body.progress?.stage,body.progress?.percent,body.progress?.detail,body.status==='error'?'error':'');
          if(body.status==='done')return body;
          if(body.status==='error')throw new Error(body.error||'生成失败');
          await new Promise(resolve=>setTimeout(resolve,400));
        }
      }
    
      function formatBytes(bytes){
        return bytes>=1048576?`${(bytes/1048576).toFixed(1)} MB`:`${Math.max(1,Math.round(bytes/1024))} KB`;
      }
    
      zone.addEventListener('keydown',event=>{if((event.key==='Enter'||event.key===' ')&&!busy){event.preventDefault();input.click();}});
      context.listenGlobal(document, 'paste', event => {
        if (busy || event.defaultPrevented || !event.clipboardData) return;
        const clipboard = event.clipboardData;
        const imageItem = [...clipboard.items].find(item =>
          item.kind === 'file' && /^(image\/png|image\/jpeg)$/.test(item.type)
        );
        const image = imageItem?.getAsFile() || [...clipboard.files].find(file =>
          /^(image\/png|image\/jpeg)$/.test(file.type)
        );
        if (!image) return;
        event.preventDefault();
        const extension = image.type === 'image/jpeg' ? 'jpg' : 'png';
        const file = new File([image], `剪贴板截图.${extension}`, {type: image.type});
        set(file);
        if (selected === file) status.textContent = '已粘贴截图，点击「识别截图」继续。';
      });
      input.addEventListener('change',()=>set(input.files[0]));
      ['dragenter','dragover'].forEach(type=>zone.addEventListener(type,event=>{event.preventDefault();if(!busy)zone.classList.add('drag')}));
      ['dragleave','drop'].forEach(type=>zone.addEventListener(type,event=>{event.preventDefault();zone.classList.remove('drag')}));
      zone.addEventListener('drop',event=>set(event.dataTransfer.files[0]));
      button.addEventListener('click',async()=>{
        if(!selected||busy)return;
        if(isImage()){
          await review.recognize(selected);
          return;
        }
        context.downloads.clear();
        const downloadVersion=context.downloads.version;
        setLoading(true);
        status.textContent='';
        status.className='status';
        result.hidden=true;
        setProgress('上传报销信息',null,'正在上传 DOCX 文件');
        const data=new FormData();
        data.append('file',selected);
        try{
          const created=await uploadJob(data);
          if(!created.job_id)throw new Error('服务器未返回生成任务编号');
          state.jobId=created.job_id;
          const completed=await waitForJob(created.job_id);
          state.result=completed;
          const response=await fetch(completed.download_url,{cache:'no-store'});
          if(!response.ok){const body=await response.json().catch(()=>({}));throw new Error(body.detail||'下载生成文件失败')}
          const blob=await response.blob();
          const disposition=response.headers.get('content-disposition')||'',filenameMatch=disposition.match(/filename\*=utf-8''([^;]+)/i);
          context.downloads.request({ blob, key: 'result', version: downloadVersion, filename: filenameMatch?decodeURIComponent(filenameMatch[1]):completed.count>1?'报销单.zip':'报销单.pdf' });
          setProgress('生成完成',100,`${completed.count||1} 张报销单已通过整体核验`);
          result.textContent=completed.count>1?`已生成 ${completed.count} 张报销单，文件已就绪，可通过下方链接再次下载。`:'PDF 已生成，整体核验通过，文件已就绪，可通过下方链接再次下载。';
          result.hidden=false;
        }catch(error){
          setProgress('生成失败',null,error.message,'error');
          status.textContent=error.message;
          status.className='status error';
        }finally{
          setLoading(false);
        }
      });
    Object.defineProperty(state, "selected", { enumerable: true, get: () => selected, set: value => { selected = value; } });
    Object.defineProperty(state, "busy", { enumerable: true, get: () => busy, set: value => { busy = value; } });
  }
  return context.lifecycle(mount);
}

function setupReview(context, byId, setLoading) {
  const panel = byId('review');
  const header = byId('headerFields');
  const rows = byId('detailRows');
  const form = byId('reviewForm');
  const message = byId('reviewMessage');
  const labels = {
    reimbursement_number: '报销编号', claimant: '报销人', department: '所属部门',
    report_date: '填报日期', contract_number: '立项号', total_amount: '报销总金额', notes: '备注'
  };
  let previewUrl;

  function field(parent, key, title, value, required = true) {
    const label = document.createElement('label');
    label.textContent = title;
    const input = document.createElement(key === 'notes' ? 'textarea' : 'input');
    input.name = key;
    input.value = value || '';
    input.required = required;
    if (required) input.placeholder = '待补录';
    if (key === 'report_date') input.type = 'date';
    if (key === 'amount' || key === 'total_amount') {
      input.inputMode = 'decimal';
      input.pattern = '[0-9]{1,6}([.][0-9]{1,2})?';
    }
    label.append(input);
    parent.append(label);
  }

  function addRow(data = {}) {
    const row = document.createElement('div');
    row.className = 'review-row';
    for (const [key, title] of Object.entries({type:'类型', purpose:'用途', amount:'金额'})) {
      field(row, key, title, data[key]);
    }
    const remove = document.createElement('button');
    remove.type = 'button';
    remove.textContent = '删除';
    remove.onclick = () => { row.remove(); balance(); };
    row.append(remove);
    rows.append(row);
    balance();
  }

  function balance() {
    const total = header.querySelector('[name="total_amount"]');
    const amounts = [...rows.querySelectorAll('[name="amount"]')];
    const complete = amounts.length && amounts.every(input => input.validity.valid);
    const sum = amounts.reduce((n, input) => n + Math.round(Number(input.value) * 100), 0);
    const diff = Math.round(Number(total.value) * 100) - sum;
    byId('balance').textContent = complete && total.validity.valid
      ? `明细合计 ${(sum / 100).toFixed(2)} 元 · 差额 ${(diff / 100).toFixed(2)} 元`
      : '请补全报销总金额和明细金额。';
    byId('exportReviewed').disabled = !complete || !total.validity.valid || diff !== 0;
  }

  function reset() {
    panel.hidden = true;
    byId('sourceImage').removeAttribute('src');
    if (previewUrl) context.revokeObjectURL(previewUrl);
    previewUrl = null;
    header.replaceChildren();
    rows.replaceChildren();
    message.textContent = '';
  }

  async function recognize(file) {
    setLoading(true);
    const status = byId('status');
    status.className = 'status';
    status.textContent = '正在识别审批截图…';
    try {
      const data = new FormData();
      data.append('file', file);
      const response = await context.fetch('/api/reimbursement/recognize', {method:'POST', body:data});
      const body = await response.json();
      if (!response.ok) throw new Error(body.detail || '识别失败，请重试');
      reset();
      previewUrl = context.createObjectURL(file);
      byId('sourceImage').src = previewUrl;
      for (const [key, title] of Object.entries(labels)) {
        field(header, key, title, body.fields[key], !['notes', 'contract_number'].includes(key));
      }
      (body.details.length ? body.details : [{}]).forEach(addRow);
      panel.hidden = false;
      status.textContent = body.missing.length ? '待补录：' + body.missing.join('、') : '请核对下方字段和明细。';
      panel.scrollIntoView({block:'start'});
    } catch (error) {
      status.className = 'status error';
      status.textContent = error.message;
    } finally { setLoading(false); }
  }

  byId('addDetail').onclick = () => addRow();
  form.oninput = balance;
  form.onsubmit = async event => {
    event.preventDefault();
    const values = element => Object.fromEntries([...element.querySelectorAll('[name]')].map(input => [input.name, input.value]));
    const payload = {fields:values(header), details:[...rows.children].map(values)};
    context.downloads.clear();
    const version = context.downloads.version;
    setLoading(true);
    byId('reviewFields').disabled = true;
    message.textContent = '正在生成并核验 PDF…';
    try {
      const response = await context.fetch('/api/reimbursement/generate-reviewed', {
        method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify(payload)
      });
      if (!response.ok) throw new Error((await response.json()).detail || '生成失败');
      context.downloads.request({blob:await response.blob(), key:'result', version, filename:'报销单.pdf'});
      message.textContent = 'PDF 已生成并通过核验。';
    } catch (error) { message.textContent = error.message; }
    finally {
      byId('reviewFields').disabled = false;
      setLoading(false);
    }
  };
  return {reset, recognize};
}
