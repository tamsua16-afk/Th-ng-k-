document.addEventListener('DOMContentLoaded', () => {
    // Globals
    window.surveyData = [];
    window.filteredData = [];
    window.selectedFilters = { dept: [], pos: [], field: [] };
    
    // Theme logic
    const themeToggleBtn = document.getElementById('theme-toggle');
    const htmlEl = document.documentElement;
    const themeIcon = themeToggleBtn.querySelector('i');

    function updateThemeOnly() {
        const isDark = htmlEl.getAttribute('data-theme') === 'dark';
        themeIcon.className = isDark ? 'bx bx-moon' : 'bx bx-sun';
        
        const textColor = isDark ? '#94a3b8' : '#475569';
        const gridColor = isDark ? 'rgba(255, 255, 255, 0.05)' : 'rgba(0, 0, 0, 0.05)';
        
        Chart.defaults.color = textColor;
        for (let id in Chart.instances) {
            const chart = Chart.instances[id];
            if (chart.options.scales?.x) {
                chart.options.scales.x.ticks.color = textColor;
                if(chart.options.scales.x.grid) chart.options.scales.x.grid.color = gridColor;
            }
            if (chart.options.scales?.y) {
                chart.options.scales.y.ticks.color = textColor;
                if(chart.options.scales.y.grid) chart.options.scales.y.grid.color = gridColor;
            }
            if(chart.config.type === 'doughnut') {
                chart.options.elements.arc.borderColor = isDark ? '#1e293b' : '#ffffff';
            }
            chart.update();
        }
    }

    themeToggleBtn.addEventListener('click', () => {
        const newTheme = htmlEl.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
        htmlEl.setAttribute('data-theme', newTheme);
        updateThemeOnly();
    });

    // Navigation logic
    document.querySelectorAll('.nav-item').forEach(item => {
        item.addEventListener('click', () => {
            document.querySelectorAll('.nav-item').forEach(n => n.classList.remove('active'));
            document.querySelectorAll('.tab-pane').forEach(t => t.classList.remove('active'));
            item.classList.add('active');
            document.getElementById(`tab-${item.getAttribute('data-target')}`).classList.add('active');
        });
    });

    // ----- CHARTING DEFAULTS -----
    const paletteMain = ['#3b82f6', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#06b6d4', '#e879f9', '#14b8a6', '#64748b'];
    const paletteDiverging = ['#ef4444', '#f97316', '#f59e0b', '#10b981', '#3b82f6'];
    
    Chart.defaults.color = '#94a3b8';
    Chart.defaults.font.family = "'Inter', sans-serif";
    Chart.defaults.plugins.tooltip.backgroundColor = 'rgba(15, 23, 42, 0.9)';
    Chart.defaults.plugins.tooltip.titleColor = '#f8fafc';
    Chart.defaults.plugins.tooltip.bodyColor = '#f8fafc';
    Chart.defaults.plugins.tooltip.padding = 10;
    Chart.defaults.plugins.tooltip.cornerRadius = 8;
    
    function renderCustomLegend(chartId, labels, colors, percentages) {
        const legendContainer = document.getElementById(`legend-${chartId}`);
        if (!legendContainer) return;
        let html = '';
        labels.forEach((label, i) => {
            const perc = percentages ? ` (${percentages[i]}%)` : '';
            html += `<div class="legend-item"><div class="legend-color" style="background-color: ${colors[i % colors.length]}"></div><span>${label}${perc}</span></div>`;
        });
        legendContainer.innerHTML = html;
    }

    function createDoughnut(id, labels, dataArr, customColors) {
        const total = dataArr.reduce((a, b) => a + b, 0);
        const percentages = dataArr.map(v => total ? Math.round((v/total)*100) : 0);
        const colors = customColors || paletteMain;
        
        new Chart(document.getElementById(id), {
            type: 'doughnut',
            data: { labels, datasets: [{ data: dataArr, backgroundColor: colors, borderWidth: 2, borderColor: '#1e293b', hoverOffset: 4 }] },
            options: {
                responsive: true, maintainAspectRatio: false, cutout: '70%',
                plugins: {
                    legend: { display: false },
                    tooltip: {
                        callbacks: {
                            label: function(ctx) { return ` ${ctx.label}: ${ctx.raw} người (${percentages[ctx.dataIndex]}%)`; }
                        }
                    }
                }
            }
        });
        renderCustomLegend(id, labels, colors, percentages);
    }

    function createBar(id, labels, dataArr, customColors, isHorizontal = false) {
        new Chart(document.getElementById(id), {
            type: 'bar',
            data: { labels, datasets: [{ data: dataArr, backgroundColor: customColors || paletteMain[0], borderRadius: 6 }] },
            options: {
                indexAxis: isHorizontal ? 'y' : 'x',
                responsive: true, maintainAspectRatio: false,
                plugins: { legend: { display: false }, tooltip: { callbacks: { label: ctx => ` ${ctx.raw} người` } } },
                scales: {
                    x: { grid: { display: !isHorizontal, color: 'rgba(255,255,255,0.05)' }, border: { display: false } },
                    y: { grid: { display: isHorizontal, color: 'rgba(255,255,255,0.05)' }, border: { display: false } }
                }
            }
        });
    }

    // ----- DYNAMIC DATA PROCESSING -----
    let C_DEPT, C_POS, C_FIELD, C_TIME, C_READY, C_CONF, C_AWARE, C_WORRY, C_FREQ, C_TOOLS, C_BARRIERS, C_TRAINING, C_EXPECT, C_JOIN;

    function processExcelData(arrayBuffer) {
        const data = new Uint8Array(arrayBuffer);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const jsonData = XLSX.utils.sheet_to_json(firstSheet, { defval: '' });
        
        if (jsonData.length === 0) return alert('File Excel trống!');
        
        window.surveyData = jsonData;
        
        const headers = Object.keys(jsonData[0]);
        const headerLower = headers.map(h => h.toLowerCase());
        
        function findCol(...keywords) {
            let excludes = [];
            if (Array.isArray(keywords[keywords.length - 1])) {
                excludes = keywords.pop();
            }
            for(let word of keywords) {
                let idx = headerLower.findIndex(h => h.includes(word) && !excludes.some(ex => h.includes(ex)));
                if(idx !== -1) return headers[idx];
            }
            return null;
        }

        C_DEPT = findCol('phòng ban', 'bộ phận', 'khối');
        C_POS = findCol('vị trí', 'chức vụ');
        C_FIELD = findCol('lĩnh vực', 'hoạt động');
        
        C_TIME = findCol('lặp lại', 'mất bao lâu', 'thời gian cho', 'thời gian', ['dấu thời gian', 'thời gian gửi']); 

        C_READY = findCol('sẵn sàng thay đổi', 'sẵn sàng ứng dụng', 'mức độ sẵn sàng', 'sẵn sàng', ['tham gia', 'hoạt động']);
        C_CONF = findCol('tự tin');
        C_AWARE = findCol('nhận thức', 'nhận định', 'coi ai là', 'góc nhìn', 'vai trò', 'đánh giá', 'nhìn nhận', 'quan điểm');
        C_WORRY = findCol('lo lắng', 'thay thế', 'lo ngại', 'e ngại', 'ảnh hưởng', 'đe dọa');
        
        C_FREQ = findCol('tần suất', 'mức độ thường xuyên', 'mức độ sử dụng');
        C_TOOLS = findCol('công cụ', 'đã sử dụng');
        C_BARRIERS = findCol('rào cản', 'khó khăn', 'trở ngại');
        C_TRAINED_BEFORE = findCol('đã từng tham gia', 'đã được đào tạo', 'từng học');
        C_TRAINING = findCol('hình thức đào tạo', 'hình thức', 'cách thức đào tạo');
        C_EXPECT = findCol('kỳ vọng', 'mong đợi');
        C_JOIN = findCol('sẵn sàng tham gia', 'hoạt động', ['thay đổi', 'ứng dụng']);
        
        populateFilters();
        applyFilters();
    }

    function populateFilters() {
        if (!C_DEPT || !C_POS || !C_FIELD) return;
        
        const depts = new Set(), pos = new Set(), fields = new Set();
        window.surveyData.forEach(row => {
            if(row[C_DEPT]) depts.add(row[C_DEPT]);
            if(row[C_POS]) pos.add(row[C_POS]);
            if(row[C_FIELD]) fields.add(row[C_FIELD]);
        });

        function setupMultiSelect(id, set, filterKey) {
            const ms = document.getElementById(id);
            if(!ms) return;
            const optionsContainer = ms.querySelector('.ms-options');
            const labelEl = ms.querySelector('.ms-label');
            
            optionsContainer.innerHTML = '';
            optionsContainer.innerHTML += `<label class="ms-option-item"><input type="checkbox" value="all" checked> <strong>Tất cả</strong></label>`;
            
            Array.from(set).sort().forEach(val => {
                optionsContainer.innerHTML += `<label class="ms-option-item"><input type="checkbox" value="${val}" checked> ${val}</label>`;
            });

            const checkboxes = optionsContainer.querySelectorAll('input');
            const allCheckbox = checkboxes[0];

            ms.onclick = (e) => {
                if(e.target.tagName !== 'INPUT' && !e.target.closest('.ms-option-item')) {
                    ms.classList.toggle('open');
                }
            };
            
            document.addEventListener('click', (e) => {
                if(!ms.contains(e.target)) ms.classList.remove('open');
            });

            checkboxes.forEach(cb => {
                cb.addEventListener('change', (e) => {
                    if(e.target.value === 'all') {
                        const isChecked = e.target.checked;
                        checkboxes.forEach(c => c.checked = isChecked);
                    } else {
                        if(!e.target.checked) allCheckbox.checked = false;
                        const others = Array.from(checkboxes).slice(1);
                        if(others.every(c => c.checked)) allCheckbox.checked = true;
                    }

                    const checkedValues = Array.from(checkboxes).slice(1).filter(c => c.checked).map(c => c.value);
                    
                    if(checkedValues.length === checkboxes.length - 1) { // all
                        window.selectedFilters[filterKey] = [];
                        labelEl.textContent = 'Tất cả';
                    } else if (checkedValues.length === 0) { // none
                        window.selectedFilters[filterKey] = ['__NONE__'];
                        labelEl.textContent = 'Ngừng chọn';
                    } else {
                        window.selectedFilters[filterKey] = checkedValues;
                        labelEl.textContent = checkedValues.length === 1 ? checkedValues[0] : `Đã chọn (${checkedValues.length})`;
                    }
                    
                    applyFilters();
                });
            });
        }

        setupMultiSelect('ms-dept', depts, 'dept');
        setupMultiSelect('ms-pos', pos, 'pos');
        setupMultiSelect('ms-field', fields, 'field');
    }

    function applyFilters() {
        window.filteredData = window.surveyData.filter(row => {
            const matchDept = window.selectedFilters.dept.length === 0 || window.selectedFilters.dept.includes(row[C_DEPT]);
            const matchPos = window.selectedFilters.pos.length === 0 || window.selectedFilters.pos.includes(row[C_POS]);
            const matchField = window.selectedFilters.field.length === 0 || window.selectedFilters.field.includes(row[C_FIELD]);
            return matchDept && matchPos && matchField;
        });

        renderDashboard(window.filteredData);
    }

    function countSingle(data, col) {
        if(!col) return {labels: [], data: []};
        const counts = {};
        data.forEach(r => { let v = r[col] || 'Khác'; counts[v] = (counts[v] || 0) + 1; });
        const sorted = Object.entries(counts).sort((a,b)=>b[1]-a[1]);
        return { labels: sorted.map(i=>i[0]), data: sorted.map(i=>i[1]) };
    }
    
    function countMulti(data, col) {
        if(!col) return {labels: [], data: []};
        const counts = {};
        data.forEach(r => { 
            let v = r[col];
            if(v) {
                v.split(/,|\n/).forEach(item => {
                    let t = item.trim();
                    if(t) counts[t] = (counts[t]||0) + 1;
                });
            }
        });
        const sorted = Object.entries(counts).sort((a,b)=>b[1]-a[1]);
        return { labels: sorted.map(i=>i[0]), data: sorted.map(i=>i[1]) };
    }

    function countScale(data, col) {
        if(!col) return {labels: [], data: []};
        const counts = {'1':0, '2':0, '3':0, '4':0, '5':0};
        data.forEach(r => {
            let v = String(r[col] || '');
            let m = v.match(/[1-5]/);
            if(m) counts[m[0]]++;
        });
        return { labels: ['Mức 1', 'Mức 2', 'Mức 3', 'Mức 4', 'Mức 5'], data: Object.values(counts) };
    }

    function countTrainingFormat(data, col) {
        if(!col) return {labels: [], data: []};
        const counts = {'Zoom Online 1h/tuần':0, 'Trực tiếp 2-3h/tuần':0, 'Theo ý công ty':0, 'Khác':0};
        data.forEach(r => {
            let v = String(r[col] || '').toLowerCase();
            if(v.includes('zoom') || v.includes('online')) counts['Zoom Online 1h/tuần']++;
            else if(v.includes('trực tiếp') || v.includes('tập trung')) counts['Trực tiếp 2-3h/tuần']++;
            else if(v.includes('ý kiến') || v.includes('công ty')) counts['Theo ý công ty']++;
            else if(v.trim()) counts['Khác']++;
        });
        const sorted = Object.entries(counts).filter(x=>x[1]>0).sort((a,b)=>b[1]-a[1]);
        return { labels: sorted.map(i=>i[0]), data: sorted.map(i=>i[1]) };
    }

    function renderDashboard(data) {
        for (let id in Chart.instances) Chart.instances[id].destroy();
        
        document.querySelectorAll('.metric-value').forEach(el => el.textContent = '-');
        if(data.length > 0) {
            document.querySelectorAll('.metric-value')[0].textContent = data.length;
            
            if(C_TRAINED_BEFORE) {
                let untrained = data.filter(r => (String(r[C_TRAINED_BEFORE])||'').toLowerCase().includes('chưa')).length;
                if(untrained === 0 && data.length > 0) untrained = 0; // if none matched
                document.querySelectorAll('.metric-value')[1].textContent = untrained;
            }

            if(C_FREQ) {
                let daily = data.filter(r => (String(r[C_FREQ])||'').toLowerCase().includes('hàng ngày')).length;
                let pct = Math.round((daily/data.length)*100);
                document.querySelectorAll('.metric-value')[2].textContent = pct + '%';
            }

            if(C_READY) {
                let r5 = data.filter(r => String(r[C_READY]||'').includes('5')).length;
                let pct2 = Math.round((r5/data.length)*100);
                document.querySelectorAll('.metric-value')[3].textContent = pct2 + '%';
            }

            if(C_WORRY) {
                let noWorry = data.filter(r => (String(r[C_WORRY])||'').toLowerCase().includes('không')).length;
                let pct3 = Math.round((noWorry/data.length)*100);
                document.querySelectorAll('.metric-value')[4].textContent = pct3 + '%';
            }
        }

        if(C_DEPT) { let d = countSingle(data, C_DEPT); createDoughnut('c1', d.labels, d.data); }
        if(C_POS) { let d = countSingle(data, C_POS); createDoughnut('c2', d.labels, d.data); }
        if(C_FIELD) { let d = countSingle(data, C_FIELD); createDoughnut('c3', d.labels, d.data); }
        if(C_TIME) { let d = countSingle(data, C_TIME); createDoughnut('c4', d.labels, d.data); }

        if(C_READY) { let d = countScale(data, C_READY); createBar('c5', d.labels, d.data, paletteDiverging); }
        if(C_CONF) { let d = countScale(data, C_CONF); createBar('c6', d.labels, d.data, paletteDiverging); }
        if(C_AWARE) { let d = countSingle(data, C_AWARE); createDoughnut('c7', d.labels, d.data); }
        if(C_WORRY) { let d = countSingle(data, C_WORRY); createDoughnut('c8', d.labels, d.data); }
        if(C_FREQ) { let d = countSingle(data, C_FREQ); createBar('c9', d.labels, d.data); }

        if(C_TOOLS) { let d = countMulti(data, C_TOOLS); createBar('c10', d.labels, d.data, null, true); }
        if(C_BARRIERS) { let d = countMulti(data, C_BARRIERS); createBar('c11', d.labels, d.data, null, true); }

        if(C_TRAINING) { let d = countTrainingFormat(data, C_TRAINING); createDoughnut('c12', d.labels, d.data); }
        if(C_EXPECT) { let d = countMulti(data, C_EXPECT); createBar('c13', d.labels, d.data, null, true); }
        if(C_JOIN) { let d = countMulti(data, C_JOIN); createBar('c14', d.labels, d.data, null, true); }

        
        const exportExcelBtn = document.getElementById('export-excel-btn');
        if(exportExcelBtn) {
            exportExcelBtn.onclick = () => {
                if(!window.filteredData || window.filteredData.length === 0) {
                    alert('Không có dữ liệu để xuất!');
                    return;
                }
                try {
                    const worksheet = XLSX.utils.json_to_sheet(window.filteredData);
                    const workbook = XLSX.utils.book_new();
                    XLSX.utils.book_append_sheet(workbook, worksheet, "BaoCaoAI");
                    XLSX.writeFile(workbook, "Bao_Cao_AI_Ngoc_Viet_Filtered.xlsx");
                } catch(e) {
                    console.error("Export error:", e);
                    alert("Có lỗi xảy ra khi xuất file!");
                }
            };
        }

        document.querySelector('.avatar').textContent = data.length;
        updateThemeOnly();
    }

    // Try to auto load the file from the local server
    const fileName = 'Khảo sát năng lực & cơ hội ứng dụng AI tại Ngọc Việt Group (Câu trả lời).xlsx';
    fetch(encodeURIComponent(fileName))
        .then(res => {
            if(!res.ok) throw new Error("Need local server");
            return res.arrayBuffer();
        })
        .then(buffer => processExcelData(buffer))
        .catch(err => {
            console.error("Không thể tự động tải file Excel. Vui lòng mở trang web thông qua Live Server hoặc HTTP server nội bộ.", err);
            alert("Lỗi: Không thể tải dữ liệu Excel. Hãy chạy trang web bằng Live Server.");
        });

});
