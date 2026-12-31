import test from 'node:test';
import { open } from './harness.mjs';
const DATA = [['Tháng','Khu vực','Sản phẩm','Doanh thu','Chi phí','Ngày'],
...Array.from({length:24},(_,i)=>[`T${i%12+1}`,['Bắc','Trung','Nam'][i%3],['Áo','Quần'][i%2],String(120+((i*37)%90)*3),String(80+((i*53)%70)*2),`${i%27+1}/${i%12+1}/2026`])];
const shot=(s,n)=>s.page.screenshot({path:`${process.env.SHOTS}/${n}.jpg`,type:'jpeg',quality:70});
const step=async(name,f)=>{try{await f()}catch(e){console.log('PICTURE',name,String(e).slice(0,400))}};
for (const theme of ['light','dark']) test('pictures '+theme, async (t) => {
  const s = await open(t);
  await s.page.setViewportSize({width:1440,height:900});
  await s.host.evaluate((el,th)=>{el.setAttribute('theme',th);el.style.width='1440px';el.style.height='900px';el.parentElement.style.cssText='width:1440px;height:900px'},theme);
  await s.fill([['Tháng','Doanh thu','Chi phí'],...Array.from({length:12},(_,i)=>[`T${i+1}`,String([320,280,410,390,520,610,580,640,600,710,690,820][i]),String([250,260,300,310,350,420,400,430,440,480,470,520][i])])]);
  const kinds=['Cột','Đường','Tròn','Vùng'];
  const at=[[370,12],[865,12],[370,320],[865,320]];
  for (let k=0;k<4;k++) await step('chart '+k, async()=>{
    await s.click(1,1);
    await s.host.getByRole('button',{name:'Chèn',exact:true}).click();
    await s.menu('Biểu đồ…').click();
    const d=s.host.getByRole('dialog');
    if(k===0){ console.log('LABELS',await d.innerText()); }
    await d.getByRole('button',{name:kinds[k],exact:true}).click({timeout:4000});
    await d.getByLabel('Tiêu đề biểu đồ').fill('Kết quả năm 2026');
    await s.page.waitForTimeout(300);
    await shot(s,`${theme}-dialog-${k}`);
    await d.getByLabel('Tiêu đề biểu đồ').press('Enter');
    await d.waitFor({state:'detached'});
    await s.host.evaluate((el,[x,y])=>{const b=el.backend;const c=b.getSheetDrawings(0).filter(d=>d.chart).at(-1);b.placeDrawing(0,c.id,{x,y,w:480,h:296});},at[k]);
    await s.page.keyboard.press('Escape');
  });
  await s.page.waitForTimeout(800); await shot(s,`${theme}-charts`);
  await step('outline',async()=>{
    const o=await open(t); await o.page.setViewportSize({width:1440,height:900});
    await o.host.evaluate((el,th)=>{el.setAttribute('theme',th);el.style.width='1440px';el.style.height='900px';el.parentElement.style.cssText='width:1440px;height:900px'},theme);
    await o.fill(DATA);
    await o.call('editOutline',0,[[1,8],[10,16],[2,4]],[[3,4]],'group'); await o.settle(); await o.page.waitForTimeout(500);
    await shot(o,`${theme}-outline`);
    await o.click(2,3);
    await o.host.getByRole('button',{name:'Chèn',exact:true}).click(); await o.menu('Bảng tổng hợp…').click(); await o.page.waitForTimeout(1200);
    {const d=o.host.getByRole('dialog');const pick=(n,v)=>d.getByRole('combobox',{name:n,exact:true}).selectOption(v);
    await pick('Dòng','Khu vực');await pick('Cột','Sản phẩm');await pick('Giá trị','Doanh thu');await o.page.waitForTimeout(500);}
    await shot(o,`${theme}-pivot-dialog`);
    await o.host.getByRole('dialog').getByRole('button',{name:'Tạo',exact:true}).click(); await o.page.waitForTimeout(1000);
    await shot(o,`${theme}-pivot`);
  });
  await step('filter',async()=>{
    const o=await open(t); await o.page.setViewportSize({width:1440,height:900});
    await o.host.evaluate((el,th)=>{el.setAttribute('theme',th);el.style.width='1440px';el.style.height='900px';el.parentElement.style.cssText='width:1440px;height:900px'},theme);
    await o.fill(DATA); await o.call('setAutoFilterRange',0,{startRow:0,startCol:0,endRow:24,endCol:5}); await o.click(1,5);
    const b=await o.box(0,5); await o.page.mouse.click(b.x+b.width-10,b.y+b.height/2); await o.page.waitForTimeout(600); await shot(o,`${theme}-filter`);
    await o.host.getByText('Bộ lọc ngày…').click(); await o.page.waitForTimeout(600); await o.host.getByRole('dialog').getByRole('combobox').first().selectOption({label:'tháng này'}).catch(async()=>console.log('PICTURE options',await o.host.getByRole('dialog').getByRole('combobox').first().innerText())); await o.page.waitForTimeout(300); await shot(o,`${theme}-filter-dialog`);
  });
});

for (const theme of ['light','dark']) for (const width of [1920,1366]) test(`tabs ${theme} ${width}`, async (t) => {
  const s = await open(t);
  await s.page.setViewportSize({width,height:500});
  await s.host.evaluate((el,[th,w])=>{el.setAttribute('theme',th);el.style.width=w+'px';el.style.height='500px';el.parentElement.style.cssText=`width:${w}px;height:500px`},[theme,width]);
  await s.fill(DATA);
  for (const name of ['Trang đầu','Chèn','Dữ liệu']) await step('tab '+name, async()=>{
    await s.host.locator('.rs-ribbon-tab',{hasText:name}).click(); await s.page.waitForTimeout(300);
    await shot(s,`tab-${theme}-${width}-${['Trang đầu','Chèn','Dữ liệu'].indexOf(name)}`);
  });
});
