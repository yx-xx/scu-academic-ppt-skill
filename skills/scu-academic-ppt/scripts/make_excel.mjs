#!/usr/bin/env node
/** Generate the user's fixed paper-outline workbook with Artifact Tool. */
import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import {createRequire} from 'node:module';
import {fileURLToPath, pathToFileURL} from 'node:url';
import {spawnSync} from 'node:child_process';

const HERE = path.dirname(fileURLToPath(import.meta.url));
const LAYOUT = JSON.parse(await fs.readFile(path.join(HERE, '../assets/excel-layout.json'), 'utf8'));
const FIELDS = ['problem', 'prior', 'content', 'route', 'experiment', 'innovation'];
const requireText = (value, label) => {
  if (typeof value !== 'string' || !value.trim()) throw new Error(label + ' 必须为非空文字；证据缺失须明确标注。');
};
export function validateInput(data) {
  if (!data || typeof data !== 'object') throw new Error('内容源必须为 JSON 对象。');
  requireText(data.source?.title, 'source.title');
  requireText(data.goal, '全篇唯一 goal');
  const count = data.point_count ?? LAYOUT.main.default_point_count;
  if (!Number.isInteger(count) || count < 1 || !Array.isArray(data.points) || data.points.length !== count)
    throw new Error('默认保留三个研究点；只有用户明确改变数量时才设置 point_count，不能为凑数虚构研究点。');
  const ids = new Set();
  data.points.forEach((point, i) => {
    for (const key of ['id', 'name', ...FIELDS, 'refs']) requireText(point[key], 'points[' + i + '].' + key);
    if (ids.has(point.id)) throw new Error('研究点 id 必须唯一：' + point.id);
    ids.add(point.id);
    if ('goal' in point || '研究目标' in point) throw new Error('研究目标只能位于顶层 goal，不能逐点设置。');
  });
  if (data.headers && JSON.stringify(data.headers) !== JSON.stringify(LAYOUT.main.headers))
    throw new Error('Excel 原栏目名称与顺序不可更改。');
  if (!Array.isArray(data.modules) || JSON.stringify(data.modules.map(m => m.name)) !== JSON.stringify(LAYOUT.story.modules))
    throw new Error('modules 必须保留 PPT 固定六部分的名称与顺序。');
  data.modules.forEach((m, i) => {
    requireText(m.claim, 'modules[' + i + '].claim');
    requireText(m.detail, 'modules[' + i + '].detail');
    if (m.pages != null && typeof m.pages !== 'string') throw new Error('PPT 页码用文字保存；尚未编排时留空。');
  });
  if (data.source.url) {
    const url = new URL(data.source.url);
    if (!['http:', 'https:'].includes(url.protocol)) throw new Error('source.url 仅接受 HTTP(S) 来源链接。');
  }
}

const literal = value => typeof value === 'string' && value.startsWith('=') ? "'" + value : value;
function pointRow(p) {
  return [p.id + '\n' + p.name, p.problem, p.prior, null, p.content, p.route, p.experiment + '\n依据：' + p.refs, p.innovation];
}
function rowHeight(values, widths, minimum = 22) {
  // Conservatively estimate wrapping at 10 pt; actual saved renders remain mandatory.
  const lines = values.map((value, col) => {
    const capacity = Math.max(1, ((widths[col] ?? 30) * 7 - 12) / (10 * 96 / 72));
    return String(value ?? '').split('\n').reduce((sum, line) => {
      const units = [...line].reduce((n, ch) => n + (/[\u0020-\u007e]/.test(ch) ? 0.55 : 1), 0);
      return sum + Math.max(1, Math.ceil(units / capacity));
    }, 0);
  });
  const height = Math.max(minimum, Math.max(...lines) * 15 + 16);
  if (height > 409) throw new Error('单行内容超出 Excel 行高上限；保留核心论述，将详细展开安排到对应 PPT 部分。');
  return height;
}
async function loadArtifact(modulesDir) {
  if (!modulesDir) return import('@oai/artifact-tool');
  const require = createRequire(path.join(path.resolve(modulesDir), 'artifact-loader.cjs'));
  return import(pathToFileURL(require.resolve('@oai/artifact-tool')).href);
}
export async function build(data, output, options = {}) {
  validateInput(data);
  const {Workbook, SpreadsheetFile, FileBlob} = await loadArtifact(options.modulesDir);
  const wb = Workbook.create();
  const a = wb.worksheets.add(LAYOUT.main.name), b = wb.worksheets.add(LAYOUT.story.name);
  const c = LAYOUT.style, font = LAYOUT.font;
  const n = data.points.length, last = 7 + n, sourceRow = last + 2;
  const merge = (s, ref, text) => { s.mergeCells(ref); s.getRange(ref).values = [[literal(text)]]; };
  const write = (s, ref, values) => { s.getRange(ref).values = values.map(row => row.map(literal)); };
  const size = (s, row, value) => { s.getRange(row + ':' + row).format.rowHeight = value; };
  const body = (s, end, rows) => {
    s.showGridLines = false;
    const r = s.getRange('A1:' + end + rows);
    r.format.font = {name:font, size:10, color:c.text};
    r.format.wrapText = true; r.format.verticalAlignment = 'center'; r.format.rowHeight = 22;
    s.getRange('A:A').format.columnWidth = c.gutter_width;
    size(s, 1, 10); size(s, 2, 28); size(s, 3, 21); size(s, 4, 10);
  };
  const title = (s, ref, text) => {
    merge(s, ref, text); s.getRange(ref).format.font = {name:font, size:14, bold:true, color:c.dark};
    s.getRange(ref).format.borders = {bottom:{style:'thin',color:c.rule}};
  };
  const header = (s, row, end, values) => {
    write(s,'B' + row + ':' + end + row,[values]); const r = s.getRange('B' + row + ':' + end + row);
    r.format.fill = c.header; r.format.font = {name:font,size:10,bold:true,color:c.dark};
    r.format.horizontalAlignment = 'center'; size(s,row,38);
  };
  body(a,'J',sourceRow+2); body(b,'G',16);
  LAYOUT.main.columns.forEach((col,i) => { a.getRange(col+':'+col).format.columnWidth=LAYOUT.main.widths[i]; });
  LAYOUT.story.columns.forEach((col,i) => { b.getRange(col+':'+col).format.columnWidth=LAYOUT.story.widths[i]; });
  title(a,LAYOUT.main.title_range,data.workbook_title || LAYOUT.main.title + '：' + data.source.title);
  merge(a,'B3:I3',LAYOUT.main.name);
  merge(a,'B5:I5',[data.source.title,data.source.authors,data.source.version].filter(Boolean).join(' · ')); size(a,5,28);
  merge(a,'B6:I6',data.organization_note || '各研究点按原栏目逐行对应；全篇只有一个总体研究目标，由各点共同支撑。'); size(a,6,32);
  header(a,7,'I',LAYOUT.main.headers);
  write(a,'B8:I'+last,data.points.map(pointRow));
  for (let i=0;i<n;i++) {
    size(a,8+i,rowHeight(pointRow(data.points[i]),LAYOUT.main.widths,110));
    a.getRange('B'+(8+i)+':I'+(8+i)).format.borders={bottom:{style:'thin',color:c.rule}};
  }
  merge(a,'E8:E'+last,data.goal); a.getRange('E8:E'+last).format.fill=c.goal;
  if (rowHeight([data.goal],[LAYOUT.main.widths[3]],22) > data.points.reduce((sum,p)=>sum+rowHeight(pointRow(p),LAYOUT.main.widths,110),0))
    throw new Error('整体目标过长；请写出完整、明确且可展示的一个目标。');
  a.getRange('B8:B'+last).format.font={name:font,size:10,bold:true,color:c.dark};
  a.getRange('B8:B'+last).format.horizontalAlignment='center';
  write(a,'B'+sourceRow,[['原文来源']]); merge(a,'C'+sourceRow+':I'+sourceRow,data.source.url || data.source.title);
  if (data.source.url) a.getRange('C'+sourceRow+':I'+sourceRow).format.font={name:font,size:10,color:c.link,underline:'single'};
  merge(a,'B'+(sourceRow+1)+':I'+(sourceRow+1),data.evidence_note || '证据说明：按所列来源梳理；缺失的验证与证据须在相应研究点中明确说明。'); size(a,sourceRow+1,34);
  merge(a,'B'+(sourceRow+2)+':I'+(sourceRow+2),data.boundary_note || '结论边界：各点结论须结合原文假设、比较条件及证据范围理解。'); size(a,sourceRow+2,34);
  a.freezePanes.freezeRows(7); a.freezePanes.freezeColumns(2);
  title(b,LAYOUT.story.title_range,LAYOUT.story.title); merge(b,'B3:F3',LAYOUT.story.name);
  merge(b,'B5:F5','Excel 保留详细分类；PPT 在固定六部分内补足概念、机制和证据解释，核心主张保持一致。'); size(b,5,32);
  write(b,'B6',[['总体研究目标']]); merge(b,'C6:F6',''); b.getRange('C6').formulas=[["='论文梳理'!E8"]];
  b.getRange('B6:F6').format.fill=c.goal; size(b,6,58);
  header(b,8,'F',LAYOUT.story.headers);
  const rows=data.modules.map((m,i)=>[m.name,m.claim,m.detail,LAYOUT.story.mapping[i],m.pages || '待编排']);
  write(b,'B9:F14',rows);
  rows.forEach((r,i)=>{size(b,9+i,rowHeight(r,LAYOUT.story.widths,66));b.getRange('B'+(9+i)+':F'+(9+i)).format.borders={bottom:{style:'thin',color:c.rule}};});
  merge(b,'B16:F16','PPT 页码以最终编排为准；总体目标固定放在“研究内容”第一页；结果、分析和整体目标评估均位于“实验设计”。'); size(b,16,34);
  b.freezePanes.freezeRows(8); b.freezePanes.freezeColumns(2);
  wb.recalculate();
  const temp=await fs.mkdtemp(path.join(os.tmpdir(),'paper-outline-'));
  try {
    const staged=path.join(temp,'outline.xlsx'), input=path.join(temp,'content.json');
    await fs.writeFile(input,JSON.stringify(data)); await (await SpreadsheetFile.exportXlsx(wb)).save(staged);
    const result=spawnSync(options.python || 'python3',[path.join(HERE,'excel_layout.py'),'finalize',staged,'--content',input],{encoding:'utf8'});
    if (result.status!==0) throw new Error(result.stderr || result.stdout || 'Excel 定稿检查失败。');
    const saved=await SpreadsheetFile.importXlsx(await FileBlob.load(staged));
    const previewDir=options.previewDir ? path.resolve(options.previewDir) : temp;
    await fs.mkdir(previewDir,{recursive:true});
    for(const [sheetName,range,name] of [[a.name,'A1:J'+(sourceRow+2),'论文梳理.png'],[b.name,'A1:G16','六部分核心观点.png']]) {
      const image=await saved.render({sheetName,range,scale:1.25,format:'png'});
      await fs.writeFile(path.join(previewDir,name),new Uint8Array(await image.arrayBuffer()));
    }
    await fs.mkdir(path.dirname(path.resolve(output)),{recursive:true}); await fs.copyFile(staged,output);
    return {output:path.resolve(output),sheets:[a.name,b.name],points:n};
  } finally { await fs.rm(temp,{recursive:true,force:true}); }
}

async function main() {
  const args=process.argv.slice(2), positional=[], options={};
  const keys={'--node-modules':'modulesDir','--python':'python','--preview-dir':'previewDir'};
  for(let i=0;i<args.length;i++) {
    if(keys[args[i]]) {if(!args[i+1])throw new Error('缺少参数：'+args[i]);options[keys[args[i]]]=args[++i];}
    else if(args[i].startsWith('--'))throw new Error('未知参数：'+args[i]);
    else positional.push(args[i]);
  }
  if(positional.length!==2)throw new Error('用法：node make_excel.mjs content.json output.xlsx [--node-modules DIR] [--preview-dir DIR]');
  const data=JSON.parse(await fs.readFile(positional[0],'utf8'));
  console.log(JSON.stringify(await build(data,positional[1],options)));
}
if(process.argv[1] && path.resolve(process.argv[1])===fileURLToPath(import.meta.url)) {
  main().catch(error=>{console.error(error.message);process.exitCode=1;});
}
