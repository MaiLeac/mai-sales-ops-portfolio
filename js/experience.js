/**
 * Professional Experience Interactive Casebook (`#experience`)
 * -----------------------------------------------------------
 * Strictly verified employment & education history based on source CVs:
 * - Xometry (12/2024 – 04/2026 · Toàn thời gian · Remote)
 * - Cennos / Wayfair (05/2021 – 11/2024 · Toàn thời gian · Remote)
 * - Sisan (02/2022 – 07/2025 · Bán thời gian / Linh hoạt · Hybrid, Hà Nội) — Supplementary
 * - Học viện Tài chính (2018 – 2022 · Hà Nội)
 */

window.initExperienceCasebook = function initExperienceCasebook() {
  const ROLES = [
    {
      id: 'xometry',
      org: 'Xometry',
      role: 'Order Processing & System Support',
      shortRole: 'Xử lý Đơn hàng & Hỗ trợ Hệ thống',
      period: '12/2024 – 04/2026',
      mode: 'Toàn thời gian · Remote',
      context: 'Môi trường gia công sản xuất B2B theo đơn đặt hàng (on-demand manufacturing) làm việc với khách hàng quốc tế và các bộ phận đa múi giờ.',
      responsibilities: [
        'Vận hành quy trình xử lý đơn hàng B2B trên Salesforce CRM và hệ thống ERP, tiếp xúc trực tiếp với SAP.',
        'Quản lý luồng ticket theo mức độ ưu tiên, deadline và cam kết SLA.',
        'Đối chiếu đơn đặt hàng (PO) với báo giá và phối hợp xử lý các sai lệch đơn hàng.',
        'Duy trì tính toàn vẹn dữ liệu đơn và trao đổi email B2B bằng tiếng Anh với khách hàng và đội ngũ quốc tế.',
      ],
      problems: 'Đơn PO gửi về có thể lệch đơn giá, quy cách kỹ thuật hoặc thiếu thông tin giao nhận so với báo giá đã chốt, đòi hỏi rà soát kỹ trước khi đẩy tiếp vào quy trình sản xuất.',
      approach: 'Thiết lập nhịp kiểm tra chéo PO–Báo giá, phân loại mức ưu tiên trên ticket theo SLA, phối hợp đúng đầu mối (Sales, Kỹ thuật, Sản xuất, Kế toán) và lưu vết trao đổi rõ ràng trên Salesforce.',
      workflow: [
        'Tiếp nhận PO & Ticket',
        'Kiểm tra PO vs Báo giá (CRM / ERP / SAP)',
        'Tách & làm rõ sai lệch',
        'Phối hợp đa bộ phận theo SLA',
        'Xác nhận lưu chuyển đơn',
      ],
      tools: ['Salesforce CRM', 'Hệ thống ERP', 'SAP (tiếp xúc trực tiếp)', 'SLA Ticket Workflows', 'Email B2B Tiếng Anh'],
      demonstrates: 'Hiểu quy trình vận hành đơn hàng B2B có kiểm soát cổng, kỷ luật xử lý ticket đúng SLA và phối hợp chính xác bằng văn bản tiếng Anh.',
    },
    {
      id: 'cennos',
      org: 'Cennos / Wayfair',
      role: 'Product Data Operations',
      shortRole: 'Vận hành Dữ liệu Sản phẩm',
      period: '05/2021 – 11/2024',
      mode: 'Toàn thời gian · Remote',
      context: 'Vận hành dữ liệu danh mục hàng hóa thương mại điện tử khối lượng lớn cho hệ thống marketplace quốc tế (Wayfair Partner Home).',
      responsibilities: [
        'Chỉnh sửa, chuẩn hóa thông tin mã hàng (SKU) và dữ liệu sản phẩm trên bảng tính và hệ thống nội bộ.',
        'Kiểm soát chất lượng (Data QA) trước khi tải dữ liệu trực tiếp lên Wayfair Partner Home.',
        'Xử lý tệp Excel dữ liệu lớn: làm sạch, tách/gộp cột, đối chiếu kiểm tra tính hợp lệ và tính toàn vẹn dữ liệu.',
        'Ứng dụng thường xuyên XLOOKUP và Pivot Table để rà soát bất thường hàng loạt.',
      ],
      problems: 'Tệp sản phẩm đầu vào thường phát sinh thiếu thuộc tính bắt buộc, trùng lặp biến thể SKU hoặc sai lệch giữa thông số kỹ thuật, mô tả và hình ảnh.',
      approach: 'Chuẩn hóa cấu trúc dữ liệu trước khi upload: viết công thức đối chiếu bằng XLOOKUP, tách lọc các ô thiếu/trùng và tổng hợp kiểm tra lại bằng Pivot Table để giảm lỗi bị từ chối khi tải lên.',
      workflow: [
        'Nhận tệp SKU dữ liệu lớn',
        'Làm sạch, tách/gộp trong Excel',
        'Đối chiếu XLOOKUP & Pivot QA',
        'Tải lên Wayfair Partner Home',
        'Khóa toàn vẹn danh mục',
      ],
      tools: ['Wayfair Partner Home', 'Microsoft Excel', 'XLOOKUP & Pivot Tables', 'SKU Data QA', 'Làm sạch & Chuẩn hóa dữ liệu'],
      demonstrates: 'Năng lực xử lý bảng tính khối lượng lớn một cách có hệ thống, nhạy bén phát hiện bản ghi trùng, thiếu trường và lỗi nhất quán dữ liệu.',
    },
    {
      id: 'sisan',
      org: 'Sisan',
      role: 'Operations Coordinator (Kinh nghiệm bổ trợ)',
      shortRole: 'Điều phối viên Vận hành',
      period: '02/2022 – 07/2025',
      mode: 'Bán thời gian / Linh hoạt · Hybrid, Hà Nội',
      context: 'Vai trò điều phối vận hành bán thời gian song song với công việc chính (sử dụng thời gian linh hoạt theo yêu cầu vận hành tại Hà Nội).',
      responsibilities: [
        'Hỗ trợ điều phối các đầu việc vận hành hàng ngày theo lịch trình linh hoạt.',
        'Sắp xếp và theo dõi lịch làm việc của nhà thầu và lịch bảo trì đúng tiến độ.',
        'Theo dõi các khoản chi phí vận hành và lưu giữ, phân loại chứng từ dịch vụ phục vụ đối soát.',
      ],
      problems: 'Nhiều đầu việc bảo trì và chứng từ chi phí phát sinh lẻ theo lịch nhà thầu dễ bị sót nếu không cập nhật tập trung.',
      approach: 'Duy trì nhật ký theo dõi lịch nhà thầu và đối chiếu chứng từ dịch vụ theo từng hạng mục để đảm bảo minh bạch và kịp thời.',
      workflow: [
        'Tiếp nhận yêu cầu bảo trì',
        'Xếp lịch nhà thầu',
        'Theo dõi tiến độ thực hiện',
        'Thu thập chứng từ dịch vụ',
        'Tổng hợp đối soát chi phí',
      ],
      tools: ['Điều phối lịch nhà thầu', 'Theo dõi chi phí', 'Quản lý chứng từ dịch vụ', 'Google Workspace'],
      demonstrates: 'Khả năng tổ chức đầu việc thực tế tại hiện trường, giữ lịch trình phối hợp chặt chẽ và quản lý chứng từ ngăn nắp.',
    },
    {
      id: 'aof',
      org: 'Học viện Tài chính',
      role: 'Cử nhân Kế toán',
      shortRole: 'Đào tạo Chính quy',
      period: '2018 – 2022',
      mode: 'Hà Nội · Việt Nam',
      context: 'Đào tạo đại học chuyên ngành Kế toán, đặt nền tảng tư duy đối soát số liệu, chứng từ và kiểm soát nội bộ.',
      responsibilities: [
        'Hệ thống hóa kiến thức kế toán doanh nghiệp, luân chuyển chứng từ và đối chiếu doanh thu – chi phí.',
        'Hình thành tư duy thận trọng với sai lệch số liệu và nguyên tắc kiểm tra chéo nguồn chứng từ.',
      ],
      problems: 'Trong vận hành bán hàng, số liệu báo giá, đơn hàng và thanh toán rất dễ vênh nếu thiếu chuẩn kiểm soát từ gốc.',
      approach: 'Áp dụng tư duy kế toán kiểm soát ("chưa đủ chứng từ thì giữ lại đối soát, không tự hợp thức hóa") vào mọi quy trình xử lý dữ liệu và đơn hàng.',
      workflow: [
        'Nền tảng Kế toán',
        'Nguyên tắc Chứng từ',
        'Đối soát Doanh thu – Chi phí',
        'Tư duy Kiểm soát Nội bộ',
      ],
      tools: ['Kế toán & Chứng từ', 'Đối soát số liệu', 'Tiếng Anh đọc/viết B2 (Email B2B)'],
      demonstrates: 'Nền tảng học thuật chuẩn chuyên ngành Tài chính – Kế toán, phù hợp trực tiếp với các vị trí Sales Operations, Sales Admin và đối soát dữ liệu.',
    },
  ];

  const timelineEl = document.getElementById('expTimeline');
  const detailEl = document.getElementById('expDetailPanel');
  if (!timelineEl || !detailEl) return;

  let activeId = ROLES[0].id;

  function render(animate = false) {
    timelineEl.innerHTML = ROLES.map(r => `
      <button type="button" class="exp-nav-btn ${r.id === activeId ? 'active' : ''}" data-role="${r.id}" aria-pressed="${r.id === activeId}">
        <span class="exp-nav-org">${r.org}</span>
        <span class="exp-nav-role">${r.shortRole}</span>
        <span class="exp-nav-date">${r.period} · ${r.mode.split('·')[0].trim()}</span>
      </button>
    `).join('');

    const cur = ROLES.find(r => r.id === activeId) || ROLES[0];

    detailEl.innerHTML = `
      <div class="exp-detail-top">
        <div>
          <h3>${cur.org} — ${cur.role}</h3>
          <div style="font-size:13px;color:var(--dark-ink-2);margin-top:4px">${cur.mode}</div>
        </div>
        <span class="exp-detail-meta">${cur.period}</span>
      </div>

      <div class="exp-6grid">
        <div class="exp-block">
          <small>01. Bối cảnh nghiệp vụ</small>
          <p>${cur.context}</p>
        </div>
        <div class="exp-block">
          <small>02. Bài toán vận hành điển hình</small>
          <p>${cur.problems}</p>
        </div>
        <div class="exp-block">
          <small>03. Trách nhiệm thực tế</small>
          <ul>${cur.responsibilities.map(item => `<li>${item}</li>`).join('')}</ul>
        </div>
        <div class="exp-block">
          <small>04. Cách tiếp cận &amp; Quy trình</small>
          <p>${cur.approach}</p>
        </div>
      </div>

      <div class="exp-block" style="margin-bottom:18px">
        <small>05. Luồng xử lý thực tế</small>
        <div class="exp-flow-strip">
          ${cur.workflow.map((step, i) => `
            <span class="exp-flow-node">${step}</span>
            ${i < cur.workflow.length - 1 ? '<span class="exp-flow-arrow" aria-hidden="true">→</span>' : ''}
          `).join('')}
        </div>
      </div>

      <div class="exp-6grid" style="margin-bottom:0">
        <div class="exp-block">
          <small>06. Công cụ &amp; Kỹ năng sử dụng</small>
          <div class="dark-tags">${cur.tools.map(t => `<span class="dark-tag">${t}</span>`).join('')}</div>
        </div>
        <div class="exp-block">
          <small>Năng lực chứng minh được</small>
          <p>${cur.demonstrates}</p>
        </div>
      </div>
    `;

    timelineEl.querySelectorAll('.exp-nav-btn').forEach(btn => {
      btn.addEventListener('click', () => {
        activeId = btn.dataset.role;
        render(true);
      });
    });

    if (animate && window.gsap && !window.matchMedia('(prefers-reduced-motion: reduce)').matches) {
      window.gsap.fromTo(detailEl, { opacity: 0.5, y: 8 }, { opacity: 1, y: 0, duration: 0.28, ease: 'power2.out' });
    }
  }

  render(false);
};
