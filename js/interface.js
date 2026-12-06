(() => {
  const wrap=document.getElementById('dataGridWrap');
  const tools=document.getElementById('selectionTools');
  const message=document.getElementById('selectionModeText');
  function selectionState(){
    const role=wrap.dataset.role;
    tools.classList.toggle('hidden',!role);
    const en=document.documentElement.lang==='en';
    const labels={timeColumn:en?'observation / time':'① 回数・時間',phaseColumn:en?'phase':'② フェーズ',dataColumn:en?'outcome':'③ 測定値'};
    message.textContent=role?(en?`Selecting ${labels[role]}. Select a column heading or drag a range.`:`${labels[role]}を選択中です。表の列名を押すか，セルをドラッグしてください。`):'';
  }
  new MutationObserver(selectionState).observe(wrap,{attributes:true,attributeFilter:['data-role']});
  document.addEventListener('scd:language',selectionState);
  // Resize graphs when containers change size, including opening the customization panel.
  let frame;
  const observer=new ResizeObserver(()=>{cancelAnimationFrame(frame);frame=requestAnimationFrame(()=>{
    for(const id of ['chart','prepChart']){const el=document.getElementById(id);if(el?._fullLayout&&el.offsetWidth&&el.offsetHeight)window.Plotly?.Plots.resize(el);}
  });});
  ['chart','prepChart'].forEach(id=>observer.observe(document.getElementById(id)));
})();
