/**
 * Wayfair / Cennos Catalog Data Cleaning Interactive Showcase
 * ---------------------------------------------------------------------------
 * Visualizes the 4-step Excel cleaning workflow for E-commerce SKU feeds
 * before uploading to Wayfair Partner Home (synthetic demo data).
 */

window.initWayfairLab = function initWayfairLab() {
  const root = document.getElementById('wayfairLabRoot');
  if (!root) return;

  const STAGES = [
    {
      id: 'raw',
      step: '00',
      label: 'File thô từ NCC',
      formula: 'Đầu vào: Feed Excel thô từ nhà cung cấp (chưa tách cột, lẫn cm/kg, sai taxonomy, trùng SKU)',
      summary: 'Dữ liệu gốc có khoảng trắng thừa, kích thước gộp 1 ô, lẫn đơn vị cm/kg, tên chất liệu tự do, 1 SKU bị lặp và 2 SKU thiếu thông tin thật.',
      counts: { total: 6, ready: 0, fixable: 4, hold: 2 },
    },
    {
      id: 'split',
      step: '01',
      label: 'Tách cột & Quy đổi',
      formula: '=TRIM(UPPER(A2))  |  Text to Columns (W×D×H)  |  =ROUND(cm/2.54, 1)  |  =ROUND(kg*2.2046, 1)',
      summary: 'Làm sạch khoảng trắng/viết hoa mã SKU, tách kích thước gộp thành W×D×H (inch) và quy đổi kg → lbs. Ô thiếu kích thước thật giữ trống, không tự điền bừa.',
      counts: { total: 6, ready: 0, fixable: 4, hold: 2 },
    },
    {
      id: 'taxonomy',
      step: '02',
      label: 'Map Wayfair (XLOOKUP)',
      formula: '=XLOOKUP(E2, Wayfair_Taxonomy!A:A, Wayfair_Taxonomy!B:B, "CẦN_XÁC_MINH")',
      summary: 'Đối chiếu chất liệu & danh mục sang bộ giá trị chuẩn của Wayfair Partner Home (vd: "Gỗ sồi + MDF" → "Solid + Manufactured Wood").',
      counts: { total: 6, ready: 3, fixable: 1, hold: 2 },
    },
    {
      id: 'dedup',
      step: '03',
      label: 'Lọc trùng & Pivot QA',
      formula: '=COUNTIF($A$2:$A$7, A2)>1  |  PivotTable: Đếm ô trống theo Danh mục & Thuộc tính bắt buộc',
      summary: 'Phát hiện dòng #4 trùng mã SOFA-OAK-01 để loại bỏ; Pivot QA khoanh vùng 2 SKU còn thiếu kích thước thật hoặc lỗi URL ảnh.',
      counts: { total: 5, ready: 3, fixable: 0, hold: 2 },
    },
    {
      id: 'gate',
      step: '04',
      label: 'Chốt Upload Partner Home',
      formula: '=IF(OR(C2="", D2="", F2="Lỗi URL"), "GIỮ_HỎI_NCC", "ĐẨY_PARTNER_HOME")',
      summary: 'Kết quả: 3 SKU sạch 100% sẵn sàng tải lên Wayfair Partner Home; 2 SKU giữ ở danh sách hỏi NCC để bổ sung thông số & ảnh gốc.',
      counts: { total: 5, ready: 3, fixable: 0, hold: 2 },
    },
  ];

  // Synthetic 6-row supplier SKU feed demonstrating real Wayfair catalog issues
  const ROWS = [
    {
      raw:      { sku: '  sofa-oak-01 ', title: 'sofa 3 chỗ gỗ sồi', dims: '180x85x75 cm', weight: '~28 kg', material: 'Gỗ sồi + MDF', img: 'https://cdn.../sofa01.jpg', status: 'Lệch định dạng', cls: 'warn', cellCls: { sku: 'cell-warn', dims: 'cell-warn', weight: 'cell-warn', material: 'cell-warn' } },
      split:    { sku: 'SOFA-OAK-01', title: 'Sofa 3 Chỗ Gỗ Sồi', dims: '70.9 × 33.5 × 29.5 in', weight: '61.7 lbs', material: 'Gỗ sồi + MDF', img: 'https://cdn.../sofa01.jpg', status: 'Chờ Map Taxonomy', cls: 'warn', cellCls: { sku: 'cell-fixed', dims: 'cell-fixed', weight: 'cell-fixed', material: 'cell-warn' } },
      taxonomy: { sku: 'SOFA-OAK-01', title: 'Sofa 3 Chỗ Gỗ Sồi', dims: '70.9 × 33.5 × 29.5 in', weight: '61.7 lbs', material: 'Solid + Manufactured Wood', img: 'https://cdn.../sofa01.jpg', status: 'Sẵn sàng Upload', cls: 'clean', cellCls: { sku: 'cell-fixed', dims: 'cell-fixed', weight: 'cell-fixed', material: 'cell-fixed' } },
      dedup:    { sku: 'SOFA-OAK-01', title: 'Sofa 3 Chỗ Gỗ Sồi', dims: '70.9 × 33.5 × 29.5 in', weight: '61.7 lbs', material: 'Solid + Manufactured Wood', img: 'https://cdn.../sofa01.jpg', status: 'Sẵn sàng Upload', cls: 'clean', cellCls: { sku: 'cell-fixed', dims: 'cell-fixed', weight: 'cell-fixed', material: 'cell-fixed' } },
      gate:     { sku: 'SOFA-OAK-01', title: 'Sofa 3 Chỗ Gỗ Sồi', dims: '70.9 × 33.5 × 29.5 in', weight: '61.7 lbs', material: 'Solid + Manufactured Wood', img: 'https://cdn.../sofa01.jpg', status: 'Đẩy Partner Home', cls: 'clean', cellCls: { sku: 'cell-fixed', dims: 'cell-fixed', weight: 'cell-fixed', material: 'cell-fixed' } },
    },
    {
      raw:      { sku: 'table-wal-02', title: 'bàn ăn walnut 6 ghế', dims: '160 x 90 x 76cm', weight: '42kg', material: 'Gỗ óc chó tự nhiên', img: 'https://cdn.../wal02.jpg', status: 'Lệch định dạng', cls: 'warn', cellCls: { sku: 'cell-warn', dims: 'cell-warn', weight: 'cell-warn', material: 'cell-warn' } },
      split:    { sku: 'TABLE-WAL-02', title: 'Bàn Ăn Walnut 6 Ghế', dims: '63.0 × 35.4 × 29.9 in', weight: '92.6 lbs', material: 'Gỗ óc chó tự nhiên', img: 'https://cdn.../wal02.jpg', status: 'Chờ Map Taxonomy', cls: 'warn', cellCls: { sku: 'cell-fixed', dims: 'cell-fixed', weight: 'cell-fixed', material: 'cell-warn' } },
      taxonomy: { sku: 'TABLE-WAL-02', title: 'Bàn Ăn Walnut 6 Ghế', dims: '63.0 × 35.4 × 29.9 in', weight: '92.6 lbs', material: 'Solid Wood (Walnut)', img: 'https://cdn.../wal02.jpg', status: 'Sẵn sàng Upload', cls: 'clean', cellCls: { sku: 'cell-fixed', dims: 'cell-fixed', weight: 'cell-fixed', material: 'cell-fixed' } },
      dedup:    { sku: 'TABLE-WAL-02', title: 'Bàn Ăn Walnut 6 Ghế', dims: '63.0 × 35.4 × 29.9 in', weight: '92.6 lbs', material: 'Solid Wood (Walnut)', img: 'https://cdn.../wal02.jpg', status: 'Sẵn sàng Upload', cls: 'clean', cellCls: { sku: 'cell-fixed', dims: 'cell-fixed', weight: 'cell-fixed', material: 'cell-fixed' } },
      gate:     { sku: 'TABLE-WAL-02', title: 'Bàn Ăn Walnut 6 Ghế', dims: '63.0 × 35.4 × 29.9 in', weight: '92.6 lbs', material: 'Solid Wood (Walnut)', img: 'https://cdn.../wal02.jpg', status: 'Đẩy Partner Home', cls: 'clean', cellCls: { sku: 'cell-fixed', dims: 'cell-fixed', weight: 'cell-fixed', material: 'cell-fixed' } },
    },
    {
      raw:      { sku: 'LAMP-BRASS-03', title: 'Đèn bàn chân đồng', dims: '30x30x48 cm', weight: '3.2 kg', material: 'Brass / Metal', img: 'https://cdn.../lamp03.jpg', status: 'Chưa chuẩn Wayfair', cls: 'warn', cellCls: { dims: 'cell-warn', weight: 'cell-warn', material: 'cell-warn' } },
      split:    { sku: 'LAMP-BRASS-03', title: 'Đèn Bàn Chân Đồng', dims: '11.8 × 11.8 × 18.9 in', weight: '7.1 lbs', material: 'Brass / Metal', img: 'https://cdn.../lamp03.jpg', status: 'Chờ Map Taxonomy', cls: 'warn', cellCls: { dims: 'cell-fixed', weight: 'cell-fixed', material: 'cell-warn' } },
      taxonomy: { sku: 'LAMP-BRASS-03', title: 'Đèn Bàn Chân Đồng', dims: '11.8 × 11.8 × 18.9 in', weight: '7.1 lbs', material: 'Metal (Brushed Brass)', img: 'https://cdn.../lamp03.jpg', status: 'Sẵn sàng Upload', cls: 'clean', cellCls: { dims: 'cell-fixed', weight: 'cell-fixed', material: 'cell-fixed' } },
      dedup:    { sku: 'LAMP-BRASS-03', title: 'Đèn Bàn Chân Đồng', dims: '11.8 × 11.8 × 18.9 in', weight: '7.1 lbs', material: 'Metal (Brushed Brass)', img: 'https://cdn.../lamp03.jpg', status: 'Sẵn sàng Upload', cls: 'clean', cellCls: { dims: 'cell-fixed', weight: 'cell-fixed', material: 'cell-fixed' } },
      gate:     { sku: 'LAMP-BRASS-03', title: 'Đèn Bàn Chân Đồng', dims: '11.8 × 11.8 × 18.9 in', weight: '7.1 lbs', material: 'Metal (Brushed Brass)', img: 'https://cdn.../lamp03.jpg', status: 'Đẩy Partner Home', cls: 'clean', cellCls: { dims: 'cell-fixed', weight: 'cell-fixed', material: 'cell-fixed' } },
    },
    {
      raw:      { sku: 'SOFA-OAK-01', title: 'Sofa 3 chỗ gỗ sồi (bản lặp)', dims: '70.9 × 33.5 × 29.5 in', weight: '61.7 lbs', material: 'Solid + Manufactured Wood', img: 'https://cdn.../sofa01.jpg', status: 'Trùng SKU', cls: 'err', isDup: true, cellCls: { sku: 'cell-error' } },
      split:    { sku: 'SOFA-OAK-01', title: 'Sofa 3 chỗ gỗ sồi (bản lặp)', dims: '70.9 × 33.5 × 29.5 in', weight: '61.7 lbs', material: 'Solid + Manufactured Wood', img: 'https://cdn.../sofa01.jpg', status: 'Trùng SKU', cls: 'err', isDup: true, cellCls: { sku: 'cell-error' } },
      taxonomy: { sku: 'SOFA-OAK-01', title: 'Sofa 3 chỗ gỗ sồi (bản lặp)', dims: '70.9 × 33.5 × 29.5 in', weight: '61.7 lbs', material: 'Solid + Manufactured Wood', img: 'https://cdn.../sofa01.jpg', status: 'Trùng SKU (Chờ lọc)', cls: 'err', isDup: true, cellCls: { sku: 'cell-error' } },
      dedup:    { removed: true },
      gate:     { removed: true },
    },
    {
      raw:      { sku: 'BENCH-OAK-04', title: 'Ghế băng gỗ sồi', dims: '(trống)', weight: '14.5 kg', material: 'Gỗ sồi', img: 'https://cdn.../bench04.jpg', status: 'Thiếu kích thước', cls: 'err', cellCls: { dims: 'cell-error', weight: 'cell-warn', material: 'cell-warn' } },
      split:    { sku: 'BENCH-OAK-04', title: 'Ghế Băng Gỗ Sồi', dims: '(trống — giữ hỏi NCC)', weight: '32.0 lbs', material: 'Gỗ sồi', img: 'https://cdn.../bench04.jpg', status: 'Thiếu kích thước', cls: 'err', cellCls: { dims: 'cell-error', weight: 'cell-fixed', material: 'cell-warn' } },
      taxonomy: { sku: 'BENCH-OAK-04', title: 'Ghế Băng Gỗ Sồi', dims: '(trống — giữ hỏi NCC)', weight: '32.0 lbs', material: 'Solid Wood (Oak)', img: 'https://cdn.../bench04.jpg', status: 'Giữ lại hỏi NCC', cls: 'err', cellCls: { dims: 'cell-error', weight: 'cell-fixed', material: 'cell-fixed' } },
      dedup:    { sku: 'BENCH-OAK-04', title: 'Ghế Băng Gỗ Sồi', dims: '(trống — giữ hỏi NCC)', weight: '32.0 lbs', material: 'Solid Wood (Oak)', img: 'https://cdn.../bench04.jpg', status: 'Giữ lại hỏi NCC', cls: 'err', cellCls: { dims: 'cell-error', weight: 'cell-fixed', material: 'cell-fixed' } },
      gate:     { sku: 'BENCH-OAK-04', title: 'Ghế Băng Gỗ Sồi', dims: '(trống — giữ hỏi NCC)', weight: '32.0 lbs', material: 'Solid Wood (Oak)', img: 'https://cdn.../bench04.jpg', status: 'Giữ hỏi NCC', cls: 'err', cellCls: { dims: 'cell-error', weight: 'cell-fixed', material: 'cell-fixed' } },
    },
    {
      raw:      { sku: 'RUG-JUTE-05', title: 'Thảm cói tự nhiên', dims: '200x300 cm', weight: '9.5 kg', material: 'Sợi cói', img: 'http://broken-link/404', status: 'Lỗi URL ảnh', cls: 'err', cellCls: { dims: 'cell-warn', weight: 'cell-warn', material: 'cell-warn', img: 'cell-error' } },
      split:    { sku: 'RUG-JUTE-05', title: 'Thảm Cói Tự Nhiên', dims: '78.7 × 118.1 in', weight: '20.9 lbs', material: 'Sợi cói', img: 'http://broken-link/404', status: 'Lỗi URL ảnh', cls: 'err', cellCls: { dims: 'cell-fixed', weight: 'cell-fixed', material: 'cell-warn', img: 'cell-error' } },
      taxonomy: { sku: 'RUG-JUTE-05', title: 'Thảm Cói Tự Nhiên', dims: '78.7 × 118.1 in', weight: '20.9 lbs', material: 'Jute / Sisal', img: 'http://broken-link/404', status: 'Giữ lại hỏi NCC', cls: 'err', cellCls: { dims: 'cell-fixed', weight: 'cell-fixed', material: 'cell-fixed', img: 'cell-error' } },
      dedup:    { sku: 'RUG-JUTE-05', title: 'Thảm Cói Tự Nhiên', dims: '78.7 × 118.1 in', weight: '20.9 lbs', material: 'Jute / Sisal', img: 'http://broken-link/404', status: 'Giữ lại hỏi NCC', cls: 'err', cellCls: { dims: 'cell-fixed', weight: 'cell-fixed', material: 'cell-fixed', img: 'cell-error' } },
      gate:     { sku: 'RUG-JUTE-05', title: 'Thảm Cói Tự Nhiên', dims: '78.7 × 118.1 in', weight: '20.9 lbs', material: 'Jute / Sisal', img: 'http://broken-link/404', status: 'Giữ hỏi NCC', cls: 'err', cellCls: { dims: 'cell-fixed', weight: 'cell-fixed', material: 'cell-fixed', img: 'cell-error' } },
    },
  ];

  let activeIdx = 0;

  function render() {
    const stage = STAGES[activeIdx];
    const visibleRows = ROWS.map((r, i) => ({ num: i + 1, data: r[stage.id] })).filter(r => !r.data.removed);

    root.innerHTML = `
      <div class="wf-head">
        <div>
          <div class="wf-kicker">MINH HỌA TRỰC QUAN · QUY TRÌNH CLEAN DATA CENNOS / WAYFAIR</div>
          <h3>Từ File NCC Lộn xộn → Catalog Chuẩn Wayfair Partner Home</h3>
        </div>
        <div class="wf-kpis" aria-label="Thống kê bước hiện tại">
          <span class="wf-kpi"><strong>${stage.counts.total}</strong> dòng</span>
          <span class="wf-kpi ok"><strong>${stage.counts.ready}</strong> đạt chuẩn</span>
          <span class="wf-kpi warn"><strong>${stage.counts.fixable}</strong> đang sửa</span>
          <span class="wf-kpi err"><strong>${stage.counts.hold}</strong> giữ hỏi NCC</span>
        </div>
      </div>

      <div class="wf-steps" role="tablist" aria-label="Các bước làm sạch dữ liệu Wayfair">
        ${STAGES.map((s, idx) => `
          <button type="button" class="lab-btn ${idx === activeIdx ? 'active-mode' : (idx < activeIdx ? 'applied' : '')}" data-wf-step="${idx}" role="tab" aria-selected="${idx === activeIdx}">
            <span class="mono">${s.step}</span> ${s.label}
          </button>
        `).join('')}
      </div>

      <div class="formula-bar">
        <div class="cell-ref-box">BƯỚC ${stage.step}</div>
        <div class="fx-badge">fx</div>
        <div class="formula-display">${stage.formula}</div>
      </div>

      <div class="wf-summary">${stage.summary}</div>

      <div class="grid-scroll">
        <table class="sheet-table wf-table">
          <thead>
            <tr>
              <th style="width:36px;text-align:center">#</th>
              <th>SKU</th>
              <th>Tên sản phẩm</th>
              <th>Kích thước (W×D×H)</th>
              <th>Trọng lượng</th>
              <th>Chất liệu (Wayfair)</th>
              <th>Ảnh sản phẩm</th>
              <th>Trạng thái</th>
            </tr>
          </thead>
          <tbody>
            ${visibleRows.map(({ num, data }) => `
              <tr class="${data.isDup ? 'row-dup' : ''}">
                <td class="row-num">${num}</td>
                <td class="mono ${data.cellCls.sku || ''}">${data.sku}</td>
                <td>${data.title}</td>
                <td class="mono ${data.cellCls.dims || ''}">${data.dims}</td>
                <td class="mono ${data.cellCls.weight || ''}">${data.weight}</td>
                <td class="${data.cellCls.material || ''}">${data.material}</td>
                <td class="mono ${data.cellCls.img || ''}">${data.img}</td>
                <td><span class="status-chip ${data.cls}">${data.status}</span></td>
              </tr>
            `).join('')}
          </tbody>
        </table>
      </div>
    `;

    root.querySelectorAll('[data-wf-step]').forEach(btn => {
      btn.addEventListener('click', () => {
        activeIdx = Number(btn.getAttribute('data-wf-step'));
        render();
      });
    });
  }

  render();
};
