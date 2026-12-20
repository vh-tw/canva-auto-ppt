const RUNTIME = 'https://cdn.jsdelivr.net/pyodide/v0.29.3/full/';
let runtimePromise;
const progress = message => self.postMessage({type:'status', message});
async function runtime() {
  if (!runtimePromise) runtimePromise = (async () => {
    progress('正在載入瀏覽器 Python 執行環境（首次使用可能需要一分鐘）…');
    importScripts(`${RUNTIME}pyodide.js`);
    const py = await loadPyodide({indexURL:RUNTIME});
    await py.loadPackage(['micropip', 'pillow', 'lxml']);
    await py.runPythonAsync("import micropip\nawait micropip.install(['python-pptx==1.0.2', 'openpyxl==3.1.5'])");
    const response = await fetch('make_ppt.py');
    if (!response.ok) throw new Error('無法載入排版核心');
    py.FS.writeFile('/home/pyodide/make_ppt.py', await response.text());
    await py.runPythonAsync('import make_ppt');
    return py;
  })().catch(e => { runtimePromise = null; throw e; });
  return runtimePromise;
}
self.onmessage = async ({data}) => {
  const {id, type} = data;
  try {
    const py = await runtime();
    py.FS.writeFile('/tmp/data.xlsx', new Uint8Array(data.bytes));
    if (type === 'inspect') {
      progress('正在檢查工作表…');
      const summary = py.runPython(`
from openpyxl import load_workbook
wb = load_workbook('/tmp/data.xlsx', read_only=True, data_only=True)
try:
    required = ['Image links', 'canva texts']
    missing = [name for name in required if name not in wb.sheetnames]
    if missing:
        raise ValueError('Missing worksheets: ' + ', '.join(missing))
    summary = ' / '.join(f'{name}: {sum(1 for _ in wb[name].iter_rows())} rows' for name in required)
finally:
    wb.close()
summary
`);
      self.postMessage({id, summary}); return;
    }
    if (type !== 'generate') throw new Error('Unknown operation');
    progress('正在載入本機圖片與字型…');
    py.runPython("import shutil\nfrom pathlib import Path\nshutil.rmtree('/job', ignore_errors=True)\nPath('/job/images').mkdir(parents=True)\nPath('/job/output').mkdir()");
    py.FS.mount(py.FS.filesystems.WORKERFS, {files:data.images}, '/job/images');
    try {
      py.FS.writeFile('/job/timesbd.ttf', new Uint8Array(await data.font.arrayBuffer()));
      const config = await (await fetch('config.json')).json();
      py.globals.set('browser_args', py.toPy(config.args));
      progress('正在依照桌面版規則排列文字與圖片…');
      const result = JSON.parse(await py.runPythonAsync(`
import json
from PIL import ImageFont
import make_ppt
from pptx import Presentation
font = ImageFont.truetype('/job/timesbd.ttf', size=240)
if font.getname() != ('Times New Roman', 'Bold'):
    raise ValueError('Please select Times New Roman Bold (timesbd.ttf).')
make_ppt.separator_title_font = lambda size: ImageFont.truetype('/job/timesbd.ttf', size=size * 10)
report_class = make_ppt.Report
run_report = report_class()
make_ppt.Report = lambda: run_report
try:
    rc = make_ppt.main(list(browser_args))
finally:
    make_ppt.Report = report_class
report = Path('/job/output/report.txt').read_text(encoding='utf-8')
if rc:
    raise RuntimeError(report)
slides = len(Presentation('/job/output/generated.pptx').slides)
json.dumps({'slides': slides, 'report': report, 'missing': len(run_report.missing_images), 'warnings': len(run_report.warnings)})
`));
      const ppt = py.FS.readFile('/job/output/generated.pptx');
      self.postMessage({id, ppt, ...result}, [ppt.buffer]);
    } finally {
      py.FS.unmount('/job/images');
      py.runPython("shutil.rmtree('/job', ignore_errors=True)");
    }
  } catch(e) { self.postMessage({id, error:String(e.message || e)}); }
};
