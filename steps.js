/**
 * steps.js
 * 实现考勤异常核对的三步完整业务逻辑、弃审核对独立板块、模板下载与交互绑定
 */

document.addEventListener('DOMContentLoaded', () => {
  // 全局内存状态（仅存在当前浏览器标签页内存中）
  const state = {
    pclvRows: null,
    pclvFileName: '',
    buluRows: null,
    buluFileName: '',
    cancelRows: null,
    cancelFileName: '',
    qishenRows: null,
    qishenFileName: '',
    gaoduanRows: null,
    gaoduanFileName: ''
  };

  // ==================== 空白表头模板下载（仅保留第一行 Title） ====================
  const BULU_TEMPLATE_HEADERS = [
    '上课时间',
    '学员姓名',
    '教师',
    '校区',
    '学管',
    '补录依据',
    '补录状态',
    '备注'
  ];

  const CANCEL_TEMPLATE_HEADERS = [
    '创建时间',
    '业务类型',
    '提交人',
    '课时包编码',
    '学员号',
    '学生姓名',
    '取消课日期',
    '起始时间',
    '科目',
    '教师姓名'
  ];

  const QISHEN_TEMPLATE_HEADERS = [
    '学员学号',
    '学生姓名',
    '取消课日期',
    '起始时间',
    '科目',
    '教师姓名'
  ];

  document.querySelectorAll('.js-dl-tpl-bulu').forEach((btn) => {
    btn.addEventListener('click', () => {
      ExcelUtils.exportHeaderOnlyTemplate(BULU_TEMPLATE_HEADERS, '学员补录详情模板.xlsx');
    });
  });

  document.querySelectorAll('.js-dl-tpl-cancel').forEach((btn) => {
    btn.addEventListener('click', () => {
      ExcelUtils.exportHeaderOnlyTemplate(CANCEL_TEMPLATE_HEADERS, '取消课工单模板.xlsx');
    });
  });

  document.querySelectorAll('.js-dl-tpl-qishen').forEach((btn) => {
    btn.addEventListener('click', () => {
      ExcelUtils.exportHeaderOnlyTemplate(QISHEN_TEMPLATE_HEADERS, '弃审模板.xlsx');
    });
  });

  // ==================== 顶部选项卡切换 ====================
  const stepCards = document.querySelectorAll('.step-card');
  const stepPanels = document.querySelectorAll('.step-panel');

  stepCards.forEach((card) => {
    card.addEventListener('click', () => {
      const targetStep = card.getAttribute('data-step');

      stepCards.forEach((c) => c.classList.remove('active'));
      stepPanels.forEach((p) => p.classList.remove('active'));

      card.classList.add('active');
      const targetPanel = document.getElementById(`panel-${targetStep}`);
      if (targetPanel) targetPanel.classList.add('active');
    });
  });

  // ==================== 通用上传框绑定（支持点击 + 拖拽） ====================
  function bindUploadBox(dropzoneId, inputId, onFileSelected) {
    const dropzone = document.getElementById(dropzoneId);
    const input = document.getElementById(inputId);
    if (!dropzone || !input) return;

    input.addEventListener('change', (e) => {
      const file = e.target.files && e.target.files[0];
      if (file) onFileSelected(file);
    });

    dropzone.addEventListener('dragover', (e) => {
      e.preventDefault();
      dropzone.classList.add('dragover');
    });

    dropzone.addEventListener('dragleave', () => {
      dropzone.classList.remove('dragover');
    });

    dropzone.addEventListener('drop', (e) => {
      e.preventDefault();
      dropzone.classList.remove('dragover');
      const file = e.dataTransfer.files && e.dataTransfer.files[0];
      if (file) onFileSelected(file);
    });
  }

  function markBoxLoaded(dropzoneId, statusId, text) {
    const box = document.getElementById(dropzoneId);
    const status = document.getElementById(statusId);
    if (box) box.classList.add('loaded');
    if (status) status.textContent = text;
  }

  // ==================== 统一文件加载入口（自动同步跨步骤文件） ====================
  async function handleLoadPclv(file) {
    try {
      const { rows } = await ExcelUtils.readExcelFile(file);
      state.pclvRows = rows;
      state.pclvFileName = file.name;

      const msg = `已加载：${file.name}（共 ${rows.length} 条记录）`;
      markBoxLoaded('dropzone-step1-pclv', 'status-step1-pclv', msg);
      markBoxLoaded('dropzone-step3-pclv', 'status-step3-pclv', msg);

      initStep1();
      if (state.buluRows) runStep3();
    } catch (err) {
      alert(err.message);
    }
  }

  async function handleLoadBulu(file) {
    try {
      const { rows } = await ExcelUtils.readExcelFile(file);
      state.buluRows = rows;
      state.buluFileName = file.name;

      const msg = `已加载：${file.name}（共 ${rows.length} 条记录）`;
      markBoxLoaded('dropzone-step2-bulu', 'status-step2-bulu', msg);
      markBoxLoaded('dropzone-step3-bulu', 'status-step3-bulu', msg);

      if (state.cancelRows) runStep2();
      if (state.pclvRows) runStep3();
    } catch (err) {
      alert(err.message);
    }
  }

  async function handleLoadCancel(file) {
    try {
      const { rows } = await ExcelUtils.readExcelFile(file);
      state.cancelRows = rows;
      state.cancelFileName = file.name;

      const msg = `已加载：${file.name}（共 ${rows.length} 条记录）`;
      markBoxLoaded('dropzone-step2-cancel', 'status-step2-cancel', msg);

      if (state.buluRows) runStep2();
    } catch (err) {
      alert(err.message);
    }
  }

  async function handleLoadQishen(file) {
    try {
      const { rows } = await ExcelUtils.readExcelFile(file);
      state.qishenRows = rows;
      state.qishenFileName = file.name;

      const msg = `已加载：${file.name}（共 ${rows.length} 条记录）`;
      markBoxLoaded('dropzone-qishen-list', 'status-qishen-list', msg);

      if (state.gaoduanRows) runQishenCheck();
    } catch (err) {
      alert(err.message);
    }
  }

  async function handleLoadGaoduan(file) {
    try {
      const { rows } = await ExcelUtils.readExcelFile(file);
      state.gaoduanRows = rows;
      state.gaoduanFileName = file.name;

      const msg = `已加载：${file.name}（共 ${rows.length} 条记录）`;
      markBoxLoaded('dropzone-qishen-gaoduan', 'status-qishen-gaoduan', msg);

      if (state.qishenRows) runQishenCheck();
    } catch (err) {
      alert(err.message);
    }
  }

  bindUploadBox('dropzone-step1-pclv', 'file-step1-pclv', handleLoadPclv);
  bindUploadBox('dropzone-step2-bulu', 'file-step2-bulu', handleLoadBulu);
  bindUploadBox('dropzone-step2-cancel', 'file-step2-cancel', handleLoadCancel);
  bindUploadBox('dropzone-step3-bulu', 'file-step3-bulu', handleLoadBulu);
  bindUploadBox('dropzone-step3-pclv', 'file-step3-pclv', handleLoadPclv);
  bindUploadBox('dropzone-qishen-list', 'file-qishen-list', handleLoadQishen);
  bindUploadBox('dropzone-qishen-gaoduan', 'file-qishen-gaoduan', handleLoadGaoduan);

  // =========================================================================
  // 第一步：前一日未打卡分类（仅学生未打卡 / 仅教师未打卡 / 双方都未打卡）
  // =========================================================================
  function initStep1() {
    if (!state.pclvRows || state.pclvRows.length === 0) return;

    // 提取所有有效日期并按升序排列，默认选中最后一天（即前一日）
    const dateSet = new Set();
    state.pclvRows.forEach((row) => {
      const d = ExcelUtils.normalizeDate(row['课次时间']);
      if (d) dateSet.add(d);
    });

    const sortedDates = Array.from(dateSet).sort();
    const selectEl = document.getElementById('step1-date-select');
    selectEl.innerHTML = sortedDates
      .map((d, i) => {
        const isLatest = i === sortedDates.length - 1;
        return `<option value="${d}" ${isLatest ? 'selected' : ''}>${d}${isLatest ? '（最新/前一日）' : ''}</option>`;
      })
      .join('');

    const latestDate = sortedDates[sortedDates.length - 1];
    renderStep1ByDate(latestDate);
  }

  function renderStep1ByDate(targetDate) {
    if (!state.pclvRows || !targetDate) return;

    const dayRows = state.pclvRows.filter(
      (row) => ExcelUtils.normalizeDate(row['课次时间']) === targetDate
    );

    const onlyStu = [];
    const onlyTea = [];
    const bothUn = [];

    dayRows.forEach((row) => {
      const stuStatus = ExcelUtils.cleanStr(row['学员考勤']);
      const teaStatus = ExcelUtils.cleanStr(row['教师考勤']);

      // 注意：迟到打卡（如 "打卡(迟1分钟)"）属于已打卡，仅严格等于 "未打卡" 才算未打卡
      const isStuUn = stuStatus === '未打卡';
      const isTeaUn = teaStatus === '未打卡';

      if (isStuUn && !isTeaUn) {
        onlyStu.push(row);
      } else if (!isStuUn && isTeaUn) {
        onlyTea.push(row);
      } else if (isStuUn && isTeaUn) {
        bothUn.push(row);
      }
    });

    document.getElementById('count-only-stu').textContent = onlyStu.length;
    document.getElementById('count-only-tea').textContent = onlyTea.length;
    document.getElementById('count-both-un').textContent = bothUn.length;

    const step1Cols = [
      { key: '课次时间', label: '课次时间' },
      { key: '校区名称', label: '校区' },
      { key: '授课方式', label: '授课方式' },
      { key: '科目', label: '科目' },
      { key: '年级', label: '年级' },
      { key: '学员姓名', label: '学员姓名' },
      {
        key: '学员考勤',
        label: '学员考勤',
        render: (r) => {
          const val = ExcelUtils.cleanStr(r['学员考勤']);
          const cls = val === '未打卡' ? 'badge-red' : 'badge-green';
          return `<span class="badge ${cls}">${ExcelUtils.escapeHtml(val)}</span>`;
        }
      },
      { key: '教师姓名', label: '教师姓名' },
      {
        key: '教师考勤',
        label: '教师考勤',
        render: (r) => {
          const val = ExcelUtils.cleanStr(r['教师考勤']);
          const cls = val === '未打卡' ? 'badge-red' : 'badge-green';
          return `<span class="badge ${cls}">${ExcelUtils.escapeHtml(val)}</span>`;
        }
      },
      { key: '学管', label: '学管' },
      { key: '备注', label: '备注' }
    ];

    ExcelUtils.renderTable('table-only-stu', onlyStu, step1Cols, '当日无“仅学生未打卡”记录');
    ExcelUtils.renderTable('table-only-tea', onlyTea, step1Cols, '当日无“仅教师未打卡”记录');
    ExcelUtils.renderTable('table-both-un', bothUn, step1Cols, '当日无“双方都未打卡”记录');

    document.getElementById('result-step1').classList.remove('hidden');
  }

  document.getElementById('step1-date-select').addEventListener('change', (e) => {
    renderStep1ByDate(e.target.value);
  });

  // =========================================================================
  // 第二步：空备注自动回填 & 超48小时弃审课次名单
  // =========================================================================
  function runStep2() {
    if (!state.buluRows || !state.cancelRows) {
      alert('请先上传《学员补录详情》和《取消课工单》两份表格！');
      return;
    }

    // 1. 构建《取消课工单》索引（时间格式统一为 YYYY-MM-DD HH:MM）
    // 联合键：统一开始时间 + 学生姓名 + 教师姓名
    const cancelMap = new Map();
    const over48QishenList = [];

    state.cancelRows.forEach((cRow) => {
      const stdStart = ExcelUtils.combineDateAndTime(cRow['取消课日期'], cRow['起始时间']);
      const stu = ExcelUtils.cleanStr(cRow['学生姓名']);
      const tea = ExcelUtils.cleanStr(cRow['教师姓名']);
      const bizType = ExcelUtils.cleanStr(cRow['业务类型']);

      if (stdStart && stu && tea) {
        const key = `${stdStart}|${stu}|${tea}`;
        // 若同一节课有多条工单，优先保留有效类型（24小时取消课/2小时内取消课/弃审）
        const existing = cancelMap.get(key);
        const isTargetType =
          bizType === '24小时取消课' || bizType === '2小时内取消课' || bizType === '弃审';
        if (!existing || isTargetType) {
          cancelMap.set(key, {
            ...cRow,
            _stdStart: stdStart,
            _bizType: bizType
          });
        }
      }

      // 独立规则：在《取消课工单》中筛查“业务类型 = 弃审”且创建时间与取消课时间相差 > 48小时
      if (bizType === '弃审') {
        const createDt = ExcelUtils.parseToDateObj(cRow['创建时间']);
        const classDt = ExcelUtils.parseToDateObj(stdStart);

        if (createDt && classDt) {
          const diffHours = (createDt.getTime() - classDt.getTime()) / (1000 * 60 * 60);
          if (Math.abs(diffHours) > 48) {
            const absH = Math.abs(diffHours).toFixed(1);
            const direction = diffHours >= 0 ? `课后 ${absH} 小时创建` : `课前 ${absH} 小时创建`;
            over48QishenList.push({
              ...cRow,
              _stdStart: stdStart,
              _createStr: ExcelUtils.cleanStr(
                cRow['创建时间'] instanceof Date
                  ? cRow['创建时间'].toLocaleString()
                  : formatCreateTimeDisplay(cRow['创建时间'])
              ),
              _diffHours: Number(diffHours.toFixed(1)),
              _diffDesc: direction
            });
          }
        }
      }
    });

    // 2. 遍历《学员补录详情》，仅处理 H 列“备注”为空的行
    let emptyRemarkCount = 0;
    const matchedCancelList = [];
    const matchedQishenList = [];
    const unmatchedEmptyList = [];

    state.buluRows.forEach((bRow) => {
      const cloned = { ...bRow };
      const remark = ExcelUtils.cleanStr(cloned['备注']);

      // 备注不为空的行保持原样，不参与匹配
      if (remark !== '') {
        return;
      }

      emptyRemarkCount++;
      const stdStart = ExcelUtils.extractStartDateTime(cloned['上课时间']);
      const stu = ExcelUtils.cleanStr(cloned['学员姓名']);
      const tea = ExcelUtils.cleanStr(cloned['教师']);
      const key = `${stdStart}|${stu}|${tea}`;

      const hit = cancelMap.get(key);
      if (hit) {
        if (hit._bizType === '24小时取消课' || hit._bizType === '2小时内取消课') {
          cloned['备注'] = '取消课工单';
          matchedCancelList.push({
            ...cloned,
            _原业务类型: hit._bizType,
            _提交人: hit['提交人']
          });
          return;
        }
        if (hit._bizType === '弃审') {
          cloned['备注'] = '弃审';
          matchedQishenList.push({
            ...cloned,
            _原业务类型: hit._bizType,
            _提交人: hit['提交人']
          });
          return;
        }
      }

      // 未命中（或命中了首课失败等无需处理的类型）归入待核实
      unmatchedEmptyList.push(cloned);
    });

    // 更新统计数字
    document.getElementById('count-step2-empty').textContent = emptyRemarkCount;
    document.getElementById('count-step2-cancel').textContent = matchedCancelList.length;
    document.getElementById('count-step2-qishen').textContent = matchedQishenList.length;
    document.getElementById('count-step2-over48').textContent = over48QishenList.length;

    // 渲染 4 张结果表
    const buluMatchedCols = [
      { key: '上课时间', label: '上课时间' },
      { key: '学员姓名', label: '学员姓名' },
      { key: '教师', label: '教师' },
      { key: '校区', label: '校区' },
      { key: '学管', label: '学管' },
      { key: '_原业务类型', label: '工单业务类型' },
      {
        key: '备注',
        label: '生成备注',
        render: (r) => {
          const cls = r['备注'] === '弃审' ? 'badge-amber' : 'badge-blue';
          return `<span class="badge ${cls}">${ExcelUtils.escapeHtml(r['备注'])}</span>`;
        }
      }
    ];

    ExcelUtils.renderTable(
      'table-step2-cancel',
      matchedCancelList,
      buluMatchedCols,
      '无新增匹配为“取消课工单”的空备注记录'
    );

    ExcelUtils.renderTable(
      'table-step2-qishen',
      matchedQishenList,
      buluMatchedCols,
      '无新增匹配为“弃审”的空备注记录'
    );

    const over48Cols = [
      { key: '_stdStart', label: '取消课时间' },
      { key: '_createStr', label: '工单创建时间' },
      {
        key: '_diffDesc',
        label: '时间差（>48h）',
        render: (r) => `<span class="badge badge-red">${ExcelUtils.escapeHtml(r._diffDesc)}</span>`
      },
      { key: '学生姓名', label: '学生姓名' },
      { key: '教师姓名', label: '教师姓名' },
      { key: '科目', label: '科目' },
      { key: '提交人', label: '提交人' },
      { key: '业务类型', label: '业务类型' }
    ];

    ExcelUtils.renderTable(
      'table-step2-over48',
      over48QishenList,
      over48Cols,
      '取消课工单中暂无超过 48 小时的弃审记录'
    );

    const unmatchedCols = [
      { key: '上课时间', label: '上课时间' },
      { key: '学员姓名', label: '学员姓名' },
      { key: '教师', label: '教师' },
      { key: '校区', label: '校区' },
      { key: '学管', label: '学管' },
      { key: '补录状态', label: '补录状态' }
    ];

    ExcelUtils.renderTable(
      'table-step2-unmatched',
      unmatchedEmptyList,
      unmatchedCols,
      '所有空备注记录均已成功匹配'
    );

    document.getElementById('result-step2').classList.remove('hidden');
  }

  function formatCreateTimeDisplay(val) {
    const dt = ExcelUtils.parseToDateObj(val);
    if (!dt) return String(val ?? '');
    const pad = (n) => String(n).padStart(2, '0');
    return `${dt.getFullYear()}-${pad(dt.getMonth() + 1)}-${pad(dt.getDate())} ${pad(dt.getHours())}:${pad(dt.getMinutes())}`;
  }

  document.getElementById('btn-run-step2').addEventListener('click', runStep2);

  // =========================================================================
  // 第三步：对比《学员补录详情》与《pclv》，列出补录表有但 pclv 没有的课次
  // =========================================================================
  function runStep3() {
    if (!state.buluRows || !state.pclvRows) {
      alert('请先上传《学员补录详情》和《pclv 考勤信息表》两份表格！');
      return;
    }

    // 建立 pclv 联合唯一键集合：统一开始时间 + 学员姓名 + 教师姓名
    const pclvKeySet = new Set();
    state.pclvRows.forEach((pRow) => {
      const stdStart = ExcelUtils.extractStartDateTime(pRow['课次时间']);
      const stu = ExcelUtils.cleanStr(pRow['学员姓名']);
      const tea = ExcelUtils.cleanStr(pRow['教师姓名']);
      if (stdStart && stu && tea) {
        pclvKeySet.add(`${stdStart}|${stu}|${tea}`);
      }
    });

    // 找出在《学员补录详情》中有、但在《pclv》中没有的课次，并记录原表对应行数
    const missingInPclv = [];
    state.buluRows.forEach((bRow, idx) => {
      const stdStart = ExcelUtils.extractStartDateTime(bRow['上课时间']);
      const stu = ExcelUtils.cleanStr(bRow['学员姓名']);
      const tea = ExcelUtils.cleanStr(bRow['教师']);
      const key = `${stdStart}|${stu}|${tea}`;
      if (!pclvKeySet.has(key)) {
        // idx 从 0 开始，第 1 行为表头，因此 Excel 实际行号为 idx + 2
        missingInPclv.push({
          _原表行数: idx + 2,
          ...bRow
        });
      }
    });

    document.getElementById('count-step3-bulu').textContent = state.buluRows.length;
    document.getElementById('count-step3-pclv').textContent = state.pclvRows.length;
    document.getElementById('count-step3-missing').textContent = missingInPclv.length;

    const step3Cols = [
      {
        key: '_原表行数',
        label: '原补录表行数',
        render: (r) => `<span class="badge badge-amber">第 ${r._原表行数} 行</span>`
      },
      { key: '上课时间', label: '上课时间' },
      { key: '学员姓名', label: '学员姓名' },
      { key: '教师', label: '教师' },
      { key: '校区', label: '校区' },
      { key: '学管', label: '学管' },
      { key: '补录状态', label: '补录状态' },
      {
        key: '备注',
        label: '备注',
        render: (r) => {
          const val = ExcelUtils.cleanStr(r['备注']);
          if (!val) return '<span style="color:#94a3b8;">（空）</span>';
          return `<span class="badge badge-blue">${ExcelUtils.escapeHtml(val)}</span>`;
        }
      }
    ];

    ExcelUtils.renderTable(
      'table-step3-missing',
      missingInPclv,
      step3Cols,
      '两表课次完全一致，《学员补录详情》中的课次在 pclv 中均已存在'
    );

    document.getElementById('result-step3').classList.remove('hidden');
  }

  document.getElementById('btn-run-step3').addEventListener('click', runStep3);

  // =========================================================================
  // 独立板块：弃审核对（检查《弃审表》中是否仍有课次残留在《高端配课表》中）
  // =========================================================================
  function runQishenCheck() {
    if (!state.qishenRows || !state.gaoduanRows) {
      alert('请先上传《弃审表》和《高端配课表》两份表格！');
      return;
    }

    // 1. 建立《高端配课表》哈希索引：统一开始时间 (YYYY-MM-DD HH:MM) + 学生姓名 + 教师姓名
    const gaoduanMap = new Map();
    state.gaoduanRows.forEach((gRow) => {
      const stdStart =
        ExcelUtils.extractStartDateTime(gRow['起始时间']) ||
        ExcelUtils.combineDateAndTime(gRow['上课日期'], gRow['起始时间']);
      const stu = ExcelUtils.cleanStr(gRow['学生姓名']);
      const tea = ExcelUtils.cleanStr(gRow['教师姓名']);

      if (stdStart && stu && tea) {
        const key = `${stdStart}|${stu}|${tea}`;
        if (!gaoduanMap.has(key)) {
          gaoduanMap.set(key, gRow);
        }
      }
    });

    // 2. 遍历《弃审表》，筛出仍存在于《高端配课表》中的未删课次
    const matchedInSystem = [];
    state.qishenRows.forEach((qRow, idx) => {
      const stdStart = ExcelUtils.combineDateAndTime(qRow['取消课日期'], qRow['起始时间']);
      const stu = ExcelUtils.cleanStr(qRow['学生姓名']);
      const tea = ExcelUtils.cleanStr(qRow['教师姓名']);
      const key = `${stdStart}|${stu}|${tea}`;

      const hit = gaoduanMap.get(key);
      if (hit) {
        const endHM = ExcelUtils.normalizeTimeHM(hit['结束时间']);
        const timeRange = endHM ? `${stdStart}-${endHM}` : stdStart;

        matchedInSystem.push({
          _原表行数: idx + 2,
          _课次时间: timeRange,
          _学员学号: ExcelUtils.cleanStr(qRow['学员学号']) || ExcelUtils.cleanStr(hit['学生编码']),
          _学生姓名: stu,
          _科目: ExcelUtils.cleanStr(qRow['科目']) || ExcelUtils.cleanStr(hit['科目']),
          _教师姓名: tea,
          _教学区: ExcelUtils.cleanStr(hit['教学区']),
          _当前学管: ExcelUtils.cleanStr(hit['当前学管']),
          _课次ID: ExcelUtils.cleanStr(hit['课次ID'])
        });
      }
    });

    document.getElementById('count-qishen-total').textContent = state.qishenRows.length;
    document.getElementById('count-qishen-gaoduan').textContent = state.gaoduanRows.length;
    document.getElementById('count-qishen-matched').textContent = matchedInSystem.length;

    const qishenCols = [
      {
        key: '_原表行数',
        label: '原弃审表行数',
        render: (r) => `<span class="badge badge-amber">第 ${r._原表行数} 行</span>`
      },
      { key: '_课次时间', label: '课次时间' },
      { key: '_学员学号', label: '学员学号' },
      { key: '_学生姓名', label: '学生姓名' },
      { key: '_科目', label: '科目' },
      { key: '_教师姓名', label: '教师姓名' },
      { key: '_教学区', label: '教学区' },
      { key: '_当前学管', label: '当前学管' },
      { key: '_课次ID', label: '系统课次ID' },
      {
        key: '_status',
        label: '核对状态',
        render: () => '<span class="badge badge-red">系统未删除</span>'
      }
    ];

    ExcelUtils.renderTable(
      'table-qishen-matched',
      matchedInSystem,
      qishenCols,
      '核对通过：《弃审表》中的所有课次均已从高端配课表中删除'
    );

    document.getElementById('result-qishen').classList.remove('hidden');
  }

  document.getElementById('btn-run-qishen').addEventListener('click', runQishenCheck);
});