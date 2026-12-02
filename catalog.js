const defaultBook = '수강편람 목록.xlsx';

function parseSlots(raw) {
  if (['', '-', '미정', '시간 미정'].includes(raw)) return [];
  let day = '';
  const slots = new Set();
  for (const token of raw.split(/[,，]/)) {
    const match = token.trim().match(/^([월화수목금토]?)\s*(\d+)$/);
    if (!match || !(match[1] || day) || +match[2] < 1 || +match[2] > 13)
      throw Error('확인할 수 없는 강의시간 표기 ‘' + raw + '’');
    day = match[1] || day;
    slots.add(day + Number(match[2]));
  }
  return [...slots];
}

function parseCatalog(bytes) {
  const workbook = XLSX.read(bytes);
  const required = ['학기', '학정번호-분반-실습', '교과목명', '학점', '강의시간'];
  const courses = new Map(), terms = new Set();
  for (const sheet of workbook.SheetNames) {
    let columns;
    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[sheet], {header: 1, raw: false});
    for (const row of rows) {
      const fields = row.map(v => String(v ?? '').trim());
      const header = fields.map(v => v.replace(/\s+/g, ''));
      if (required.every(k => header.includes(k))) { columns = header; continue; }
      if (!columns) continue;
      const get = k => fields[columns.indexOf(k)] || '';
      const name = get('교과목명');
      if (!name || ['Y','폐강','예'].includes(get('폐강여부').toUpperCase())) continue;
      const term = get('학기'), id = get('학정번호-분반-실습');
      if (!term || !id) throw Error(name + '의 학기 또는 학정번호가 비어 있습니다.');
      terms.add(term);
      if (terms.size > 1) throw Error('한 학기의 강의만 담은 편람을 선택하세요.');
      if (courses.has(id)) throw Error('중복된 학정번호·분반 ' + id);
      const credits = Number(get('학점')), time = get('강의시간');
      if (!get('학점') || !Number.isFinite(credits) || credits < 0)
        throw Error(name + '의 학점을 확인하세요.');
      let slots;
      try { slots = parseSlots(time); } catch (e) { throw Error(name + ' · ' + e.message); }
      courses.set(id, {id, name, credits, slots, time: slots.length ? time : '시간 미정',
        prof: get('담당교수') || '담당교수 미정', group: get('과목군') || '기타', room: get('강의실') || '강의실 미정'});
    }
  }
  if (!courses.size) throw Error('개설 강의를 찾을 수 없습니다. 편람의 열 제목을 확인하세요.');
  return [[...terms][0], [...courses.values()]];
}

async function initCatalogPicker(showCatalog) {
  const picker = document.getElementById('book'), local = document.getElementById('local');
  const status = document.getElementById('source'), layout = document.querySelector('.layout');
  let latest = 0;
  const localFiles = new Map();
  const add = (name, value) => {
    if (![...picker.options].some(o => o.value === value)) picker.add(new Option(name, value));
  };
  async function load(value) {
    const ticket = ++latest, file = localFiles.get(value);
    const name = file ? file.name : value;
    layout.dataset.loading = '';
    document.querySelector('.term').textContent = '';
    status.textContent = name + ' 읽는 중…';
    try {
      let bytes;
      if (file) bytes = await file.arrayBuffer();
      else {
        if (location.protocol === 'file:') throw Error('내 파일 선택에서 엑셀 파일을 열어주세요.');
        const response = await fetch('./' + encodeURIComponent(name), {cache:'no-store'});
        if (!response.ok) throw Error('같은 폴더에 해당 엑셀 파일이 있는지 확인하세요.');
        bytes = await response.arrayBuffer();
      }
      if (ticket !== latest) return;
      const [term, courses] = parseCatalog(bytes);
      showCatalog(term, courses);
      status.textContent = name + ' · ' + courses.length + '개 강의';
      delete layout.dataset.loading;
    } catch (err) {
      if (ticket === latest) status.textContent = name + ' · ' + err.message;
    }
  }
  picker.onchange = () => load(picker.value);
  local.onchange = () => {
    const file = local.files[0];
    if (!file) return;
    const id = 'local:' + file.name;
    localFiles.set(id, file); add(file.name + ' (내 파일)', id);
    picker.value = id; local.value = ''; load(id);
  };
  if (location.protocol === 'file:') { load(defaultBook); return; }
  // Resolve the actual published spelling, including decomposed Korean filenames.
  const initial = latest;
  try {
    const response = await fetch('./catalogs.json', {cache:'no-store'});
    if (response.ok) {
      const names = await response.json();
      for (const name of names) {
        if (typeof name !== 'string' || /[/\\]/.test(name) || !/\.xlsx$/i.test(name)) continue;
        if (name.normalize('NFC') === defaultBook) picker.options[0].value = name;
        else add(name, name);
      }
    }
  } catch { /* Plain static servers can still serve the default workbook. */ }
  if (latest === initial) load(picker.value);
}
