// ============================================================================
//  games.js - 9 themes + 10 interactive offline PowerPoint games (OOXML)
//  Every game uses real PowerPoint click triggers & hyperlinks (zero macros!).
// ============================================================================

(function (global) {
  'use strict';

  const THEMES = {
    vui_nhon:  { id: 'vui_nhon',  label: 'Vui nhộn',   bg1: 'FFF9E6', bg2: 'FFDEAD', primary: 'BF360C', accent: '1565C0', good: '1E6E24', bad: 'C62828', text: '3E2723', onPrimary: 'FFFFFF', card: 'FFFFFF', rounded: true,  big: 1.0 },
    mam_non:   { id: 'mam_non',   label: 'Mầm non',    bg1: 'E1F5FE', bg2: 'FFF9C4', primary: 'C83C00', accent: '6A1B9A', good: '2E7D32', bad: 'C62828', text: '37474F', onPrimary: 'FFFFFF', card: 'FFFFFF', rounded: true,  big: 1.1 },
    tieu_hoc:  { id: 'tieu_hoc',  label: 'Tiểu học',   bg1: 'E3F2FD', bg2: 'FFECB3', primary: '0D47A1', accent: 'BF360C', good: '1B5E20', bad: 'B71C1C', text: '1A237E', onPrimary: 'FFFFFF', card: 'FFFFFF', rounded: true,  big: 1.0 },
    trung_hoc: { id: 'trung_hoc', label: 'Trung học',  bg1: 'F5F6F8', bg2: 'E1E5EC', primary: '37474F', accent: '00695C', good: '1B5E20', bad: 'B71C1C', text: '212121', onPrimary: 'FFFFFF', card: 'FFFFFF', rounded: true,  big: 1.0 },
    toi_gian:  { id: 'toi_gian',  label: 'Tối giản',   bg1: 'FAFBFD', bg2: 'E4E9F2', primary: '1F3864', accent: '00695C', good: '1B5E20', bad: 'B71C1C', text: '212529', onPrimary: 'FFFFFF', card: 'FFFFFF', rounded: false, big: 1.0 },
    bien_xanh: { id: 'bien_xanh', label: 'Biển xanh',  bg1: 'E8F7FF', bg2: 'B3E5FC', primary: '01579B', accent: '006978', good: '00695C', bad: 'B71C1C', text: '012D55', onPrimary: 'FFFFFF', card: 'FFFFFF', rounded: true,  big: 1.0 },
    rung_xanh: { id: 'rung_xanh', label: 'Rừng xanh',  bg1: 'F3F9EC', bg2: 'CCE6B2', primary: '1B5E20', accent: '823C0A', good: '1E6E24', bad: 'B71C1C', text: '143716', onPrimary: 'FFFFFF', card: 'FFFFFF', rounded: true,  big: 1.0 },
    dem_sao:   { id: 'dem_sao',   label: 'Đêm sao',    bg1: '101A38', bg2: '2C1854', primary: 'FFC107', accent: '00BCD4', good: '66BB6A', bad: 'FF7068', text: 'FFFFFF', onPrimary: '191919', card: '212F5A', rounded: true,  big: 1.0 },
    keo_ngot:  { id: 'keo_ngot',  label: 'Kẹo ngọt',   bg1: 'FDECF2', bg2: 'F8C8DC', primary: 'AD1457', accent: '5E35B1', good: '1E6E24', bad: 'B71C1C', text: '4A142E', onPrimary: 'FFFFFF', card: 'FFFFFF', rounded: true,  big: 1.0 }
  };

  const BOX_PALETTE = ['E65100', '1565C0', '2E7D32', '6A1B9A', 'C2185B', '00838F', 'EF6C00', '283593', '558B2F', 'AD1457', '0277BD', '4527A0'];

  const LANG = {
    vi: {
      trueLabel: 'ĐÚNG', falseLabel: 'SAI',
      correct: 'Chính xác!', wrong: 'Chưa đúng, thử lại nhé!',
      showAns: 'Xem đáp án', backBoard: '← Quay lại bảng',
      question: 'Câu', hint: 'Bấm vào đáp án để kiểm tra',
      flipHint: 'Bấm vào thẻ để xem mặt sau',
      puzzleHint: 'Bấm vào từng mảnh ghép để mở hình bí ẩn',
      crosswordHint: 'Bấm vào số hàng để mở chữ cái',
      factTrue: 'THẬT', factFalse: 'GIẢ (Đáp án)',
      boardHint: 'Bấm vào một ô để mở câu hỏi',
      giftPrefix: 'Hộp quà', fruitPrefix: 'Quả số',
      answerLabel: 'Đáp án:'
    },
    en: {
      trueLabel: 'TRUE', falseLabel: 'FALSE',
      correct: 'Correct!', wrong: 'Not quite, try again!',
      showAns: 'Show Answer', backBoard: '← Back to Board',
      question: 'Question', hint: 'Click an option to check',
      flipHint: 'Click the card to reveal the answer',
      puzzleHint: 'Click each tile to uncover the mystery picture',
      crosswordHint: 'Click a row number to reveal the word',
      factTrue: 'TRUE', factFalse: 'LIE (Answer)',
      boardHint: 'Click a tile to open its question',
      giftPrefix: 'Gift', fruitPrefix: 'Fruit',
      answerLabel: 'Answer:'
    }
  };

  const GAMES = [
    {
      id: 'LOAITRU',
      name: 'Trắc nghiệm loại trừ',
      icon: '🎯',
      level: 'TH, TrH',
      desc: 'Câu hỏi A, B, C, D. Bấm đáp án sai sẽ mờ đi, bấm đáp án đúng sẽ sáng xanh + hiện giải thích.',
      columns: ['Câu hỏi', 'Đáp án A', 'Đáp án B', 'Đáp án C', 'Đáp án D', 'Đáp án đúng (A/B/C/D)', 'Giải thích (tuỳ chọn)'],
      sampleTitle: 'Trắc nghiệm Kiến thức',
      sampleRows: [
        ['Thủ đô của Việt Nam là thành phố nào?', 'TP. Hồ Chí Minh', 'Hà Nội', 'Đà Nẵng', 'Huế', 'B', 'Hà Nội là thủ đô của nước CHXHCN Việt Nam.'],
        ['Hành tinh nào gần Mặt Trời nhất?', 'Sao Thủy', 'Sao Kim', 'Trái Đất', 'Sao Hỏa', 'A', 'Sao Thủy (Mercury) có quỹ đạo gần Mặt Trời nhất.'],
        ['Kết quả của phép tính 12 × 8 là bao nhiêu?', '84', '92', '96', '104', 'C', '12 × 8 = 96.']
      ]
    },
    {
      id: 'DUNGSAI',
      name: 'Đúng hay Sai',
      icon: '✅',
      level: 'MN, TH, TrH',
      desc: 'Mỗi nhận định một slide. Bấm ĐÚNG hoặc SAI để hiện kết quả và lời giải thích.',
      columns: ['Nhận định / Câu hỏi', 'Đáp án (Đúng / Sai)', 'Giải thích (tuỳ chọn)'],
      sampleTitle: 'Thử thách Đúng hay Sai',
      sampleRows: [
        ['Cá heo là một loài cá sống dưới nước.', 'Sai', 'Cá heo là động vật có vú (thú biển), không phải cá.'],
        ['Nước sôi ở 100 độ C tại áp suất khí quyển tiêu chuẩn.', 'Đúng', 'Ở mực nước biển (1 atm), nước tinh khiết sôi ở 100°C.'],
        ['Một năm nhuận có 366 ngày.', 'Đúng', 'Tháng 2 năm nhuận có 29 ngày nên cả năm có 366 ngày.']
      ]
    },
    {
      id: 'HOPQUA',
      name: 'Hộp quà bí mật',
      icon: '🎁',
      level: 'MN, TH',
      desc: 'Bảng hộp quà đánh số nối thẳng tới từng câu hỏi, có nút Xem đáp án và Quay lại bảng.',
      columns: ['Câu hỏi', 'Đáp án', 'Phần thưởng (tuỳ chọn)'],
      sampleTitle: 'Hộp Quà Bí Mật',
      sampleRows: [
        ['Con gì kêu meo meo và thích bắt chuột?', 'Con mèo', '+10 điểm'],
        ['5 + 7 bằng mấy?', '12', 'Tràng pháo tay'],
        ['Mùa nào trong năm có hoa đào nở rộ ở miền Bắc?', 'Mùa xuân', '+1 ngôi sao'],
        ['Cầu vồng có bao nhiêu màu cơ bản?', '7 màu', '+10 điểm'],
        ['Quả gì màu đỏ, ruột đỏ, hạt đen, vỏ xanh?', 'Quả dưa hấu', '1 sticker'],
        ['Sông nào dài nhất thế giới?', 'Sông Nile (hoặc Amazon)', '+20 điểm']
      ]
    },
    {
      id: 'BANGDIEM',
      name: 'Bảng ô điểm (Jeopardy)',
      icon: '🏆',
      level: 'TH, TrH',
      desc: 'Bảng nhiều chủ đề và mức điểm (100, 200, 300...). Bấm ô để nhảy tới câu hỏi.',
      columns: ['Chủ đề', 'Điểm', 'Câu hỏi', 'Đáp án'],
      sampleTitle: 'Bảng Ô Điểm Thi Đua',
      sampleRows: [
        ['Toán học', '100', '25 + 37 = ?', '62'],
        ['Toán học', '200', 'Hình vuông cạnh 6cm có diện tích bao nhiêu?', '36 cm²'],
        ['Toán học', '300', 'Tìm x biết 3x - 9 = 12', 'x = 7'],
        ['Khoa học', '100', 'Thực vật quang hợp nhờ chất màu xanh gì?', 'Diệp lục'],
        ['Khoa học', '200', 'Khí nào chiếm tỉ lệ lớn nhất trong không khí?', 'Khí Nitơ (~78%)'],
        ['Khoa học', '300', 'Cơ quan nào bơm máu đi khắp cơ thể?', 'Tim'],
        ['Lịch sử', '100', 'Bác Hồ đọc Tuyên ngôn Độc lập ngày nào?', '02/09/1945'],
        ['Lịch sử', '200', 'Chiến thắng Điện Biên Phủ diễn ra năm nào?', '1954'],
        ['Lịch sử', '300', 'Vị vua nào dời đô về Thăng Long năm 1010?', 'Lý Thái Tổ']
      ]
    },
    {
      id: 'LATTHE',
      name: 'Lật thẻ trí nhớ',
      icon: '🃏',
      level: 'MN, TH, TrH',
      desc: 'Lưới thẻ úp đánh số ghép cặp câu hỏi – đáp án (hoặc từ vựng – nghĩa). Bấm thẻ để lật mở.',
      columns: ['Vế 1 (Thẻ A)', 'Vế 2 (Thẻ B)'],
      sampleTitle: 'Lật Thẻ Trí Nhớ',
      sampleRows: [
        ['Apple', 'Quả táo'],
        ['Cat', 'Con mèo'],
        ['Sun', 'Mặt Trời'],
        ['Book', 'Quyển sách'],
        ['Water', 'Nước'],
        ['School', 'Trường học']
      ]
    },
    {
      id: 'OCHU',
      name: 'Ô chữ hàng ngang',
      icon: '🔤',
      level: 'TH, TrH',
      desc: 'Bảng ô chữ hàng ngang kèm gợi ý. Bấm vào số hàng để mở chữ cái từng hàng.',
      columns: ['Từ đáp án (viết liền không dấu hoặc có dấu)', 'Gợi ý hàng ngang'],
      sampleTitle: 'Giải Ô Chữ Bí Ẩn',
      sampleRows: [
        ['HANOI', 'Thủ đô nghìn năm văn hiến của Việt Nam'],
        ['HOASEN', 'Loài hoa biểu tượng mọc trong đầm'],
        ['AODAIVN', 'Trang phục truyền thống nổi tiếng'],
        ['TRUONGSA', 'Quần đảo thiêng liêng ngoài biển Đông'],
        ['PHOBO', 'Món ăn truyền thống nổi tiếng thế giới']
      ]
    },
    {
      id: 'MANHGHEP',
      name: 'Mảnh ghép bí ẩn',
      icon: '🧩',
      level: 'MN, TH, TrH',
      desc: 'Ảnh hoặc đáp án bí ẩn được che bởi các mảnh ghép đánh số. Bấm từng mảnh ghép để lật mở dần!',
      columns: ['Câu hỏi để mở mảnh ghép', 'Đáp án'],
      supportsImage: true,
      sampleTitle: 'Mảnh Ghép Bí Ẩn',
      sampleSecret: 'VỊNH HẠ LONG',
      sampleRows: [
        ['3 × 4 bằng mấy?', '12'],
        ['Con vật nào là chúa sơn lâm?', 'Con hổ / Sư tử'],
        ['Màu đỏ pha màu vàng ra màu gì?', 'Màu cam'],
        ['1 giờ có bao nhiêu phút?', '60 phút'],
        ['Thủ đô của Nhật Bản là gì?', 'Tokyo'],
        ['Trái Đất quay quanh hành tinh/ngôi sao nào?', 'Mặt Trời']
      ]
    },
    {
      id: 'HAIQUA',
      name: 'Hái quả',
      icon: '🍎',
      level: 'MN, TH',
      desc: 'Mỗi quả táo/bóng bay đánh số là một câu hỏi. Bấm vào quả để nhảy tới câu hỏi và quay lại.',
      columns: ['Câu hỏi', 'Đáp án'],
      sampleTitle: 'Hái Quả Kiến Thức',
      sampleRows: [
        ['Kể tên 3 loại trái cây màu đỏ?', 'Táo, dâu tây, dưa hấu...'],
        ['10 - 4 bằng mấy?', '6'],
        ['Con gà đẻ ra cái gì?', 'Quả trứng'],
        ['Mùa đông thời tiết như thế nào?', 'Lạnh'],
        ['Chữ cái đầu tiên trong bảng chữ cái tiếng Việt?', 'Chữ A'],
        ['Bàn tay có mấy ngón?', '5 ngón']
      ]
    },
    {
      id: 'THEGHINHO',
      name: 'Thẻ ghi nhớ (Flashcards)',
      icon: '📇',
      level: 'TH, TrH',
      desc: 'Thẻ học hai mặt. Bấm vào mặt trước để lật mở mặt sau (đáp án / định nghĩa).',
      columns: ['Mặt trước (Thuật ngữ / Câu hỏi)', 'Mặt sau (Định nghĩa / Đáp án)'],
      sampleTitle: 'Thẻ Ghi Nhớ Ôn Tập',
      sampleRows: [
        ['Photosynthesis', 'Quá trình quang hợp ở thực vật'],
        ['Công thức tính diện tích hình tròn', 'S = π × r²'],
        ['Định luật II Newton', 'F = m × a']
      ]
    },
    {
      id: 'HAITHAT',
      name: 'Hai thật một giả',
      icon: '🕵️',
      level: 'TrH',
      desc: '3 nhận định trên mỗi slide. Bấm từng nhận định để kiểm tra đâu là câu GIẢ và xem giải thích.',
      columns: ['Nhận định 1', 'Nhận định 2', 'Nhận định 3', 'Câu giả là số mấy (1/2/3)', 'Giải thích'],
      sampleTitle: 'Hai Thật Một Giả',
      sampleRows: [
        ['Ánh sáng truyền nhanh hơn âm thanh.', 'Kim cương là khoáng vật tự nhiên cứng nhất.', 'Mặt Trăng tự phát ra ánh sáng.', '3', 'Mặt Trăng không tự phát sáng mà phản chiếu ánh sáng Mặt Trời.'],
        ['Việt Nam nằm ở Đông Nam Á.', 'Sông Mê Kông chảy qua miền Bắc Việt Nam.', 'Đỉnh Fansipan là nóc nhà Đông Dương.', '2', 'Sông Mê Kông (Cửu Long) chảy qua miền Nam Việt Nam.']
      ]
    }
  ];

  // ---- Layout helpers -------------------------------------------------------
  function shapeType(theme) {
    return theme.rounded ? 'roundRect' : 'rect';
  }

  function addHeader(slide, theme, title, badgeText) {
    slide.setBg(theme.bg1, theme.bg2);
    // Top bar
    slide.addShape({
      type: 'rect', x: 0, y: 0, w: 960, h: 64,
      fill: theme.primary, text: title,
      fontSize: Math.round(24 * theme.big), bold: true,
      color: theme.onPrimary, align: 'l', marginX: 28,
      name: 'Header'
    });
    if (badgeText) {
      slide.addShape({
        type: shapeType(theme), x: 770, y: 12, w: 165, h: 40,
        fill: theme.accent, text: badgeText,
        fontSize: 16, bold: true, color: 'FFFFFF',
        radius: 0.25, name: 'Badge'
      });
    }
  }

  function addFooterHint(slide, theme, hintText) {
    slide.addShape({
      type: 'rect', x: 24, y: 506, w: 912, h: 28,
      fill: null, text: hintText,
      fontSize: 13, italic: true, color: theme.text,
      align: 'ctr', name: 'FooterHint'
    });
  }

  function shuffle(arr) {
    const a = arr.slice();
    for (let i = a.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [a[i], a[j]] = [a[j], a[i]];
    }
    return a;
  }

  // ---- Game builders --------------------------------------------------------
  function buildLoaiTru(deck, cfg) {
    const { theme, L, title, rows } = cfg;
    const labels = ['A', 'B', 'C', 'D'];
    rows.forEach((r, idx) => {
      const s = deck.addSlide();
      addHeader(s, theme, title, `${L.question} ${idx + 1}/${rows.length}`);

      // Question card
      s.addShape({
        type: shapeType(theme), x: 40, y: 84, w: 880, h: 124,
        fill: theme.card, line: theme.primary, lineW: 2,
        text: r[0] || '', fontSize: Math.round(24 * theme.big), bold: true,
        color: theme.text, shadow: true, marginX: 20, name: 'Question'
      });

      const ansLetter = String(r[5] || 'A').trim().toUpperCase().charAt(0);
      const ansIdx = Math.max(0, labels.indexOf(ansLetter));
      const explain = r[6] ? `\n${r[6]}` : '';

      // Correct banner (hidden until right answer clicked)
      const okId = s.addShape({
        type: shapeType(theme), x: 40, y: 422, w: 880, h: 76,
        fill: theme.good, text: `★ ${L.correct} (${labels[ansIdx]})${explain}`,
        fontSize: 18, bold: true, color: 'FFFFFF', shadow: true, name: 'CorrectBanner'
      });

      const coords = [
        [40, 228], [492, 228],
        [40, 326], [492, 326]
      ];
      coords.forEach(([x, y], i) => {
        const optText = `${labels[i]}.  ${r[i + 1] || ''}`;
        const optId = s.addShape({
          type: shapeType(theme), x, y, w: 428, h: 82,
          fill: theme.card, line: theme.accent, lineW: 2.2,
          text: optText, fontSize: Math.round(20 * theme.big), bold: true,
          color: theme.text, align: 'l', marginX: 20, shadow: true,
          name: `Opt_${labels[i]}`
        });
        if (i === ansIdx) {
          // Green highlight overlay + banner appear on click
          const hiId = s.addShape({
            type: shapeType(theme), x, y, w: 428, h: 82,
            fill: theme.good, text: `✓  ${optText}`,
            fontSize: Math.round(20 * theme.big), bold: true,
            color: 'FFFFFF', align: 'l', marginX: 20, name: `Win_${labels[i]}`
          });
          s.addTrigger(optId, hiId, 'entr', 300);
          s.addTrigger(optId, okId, 'entr', 350);
        } else {
          // Wrong option fades out when clicked!
          s.addTrigger(optId, optId, 'exit', 350);
        }
      });

      addFooterHint(s, theme, L.hint);
    });
  }

  function buildDungSai(deck, cfg) {
    const { theme, L, title, rows } = cfg;
    rows.forEach((r, idx) => {
      const s = deck.addSlide();
      addHeader(s, theme, title, `${L.question} ${idx + 1}/${rows.length}`);

      s.addShape({
        type: shapeType(theme), x: 50, y: 92, w: 860, h: 160,
        fill: theme.card, line: theme.primary, lineW: 2.5,
        text: r[0] || '', fontSize: Math.round(26 * theme.big), bold: true,
        color: theme.text, shadow: true, marginX: 24, name: 'Statement'
      });

      const rawAns = String(r[1] || '').trim().toLowerCase();
      const isTrue = rawAns.startsWith('đ') || rawAns.startsWith('d') || rawAns.startsWith('t') || rawAns === '1';
      const explain = r[2] ? `\n${r[2]}` : '';

      const btnTrue = s.addShape({
        type: shapeType(theme), x: 90, y: 278, w: 360, h: 112,
        fill: theme.good, text: `✔  ${L.trueLabel}`,
        fontSize: Math.round(30 * theme.big), bold: true, color: 'FFFFFF', shadow: true,
        name: 'BtnTrue'
      });
      const btnFalse = s.addShape({
        type: shapeType(theme), x: 510, y: 278, w: 360, h: 112,
        fill: theme.bad, text: `✘  ${L.falseLabel}`,
        fontSize: Math.round(30 * theme.big), bold: true, color: 'FFFFFF', shadow: true,
        name: 'BtnFalse'
      });

      const okBanner = s.addShape({
        type: shapeType(theme), x: 50, y: 412, w: 860, h: 86,
        fill: theme.good, text: `★ ${L.correct}${explain}`,
        fontSize: 19, bold: true, color: 'FFFFFF', shadow: true, name: 'BannerOK'
      });
      const noBanner = s.addShape({
        type: shapeType(theme), x: 50, y: 412, w: 860, h: 86,
        fill: theme.bad, text: `✘ ${L.wrong}`,
        fontSize: 19, bold: true, color: 'FFFFFF', shadow: true, name: 'BannerWrong'
      });

      if (isTrue) {
        s.addTrigger(btnTrue, okBanner, 'entr', 300);
        s.addTrigger(btnFalse, noBanner, 'entr', 300);
      } else {
        s.addTrigger(btnFalse, okBanner, 'entr', 300);
        s.addTrigger(btnTrue, noBanner, 'entr', 300);
      }
      addFooterHint(s, theme, L.hint);
    });
  }

  function buildBoardWithQuestions(deck, cfg, iconChar, prefixLabel, isFruit) {
    const { theme, L, title, rows } = cfg;
    const board = deck.addSlide();
    addHeader(board, theme, title, `${rows.length} ${isFruit ? '🍎' : '🎁'}`);

    const n = rows.length;
    const cols = n <= 4 ? 2 : n <= 6 ? 3 : n <= 12 ? 4 : 5;
    const numRows = Math.ceil(n / cols);
    const padX = 48, padY = 86, gap = 18;
    const cellW = (960 - padX * 2 - gap * (cols - 1)) / cols;
    const cellH = Math.min(130, (410 - gap * (numRows - 1)) / numRows);
    const startY = padY + (410 - (cellH * numRows + gap * (numRows - 1))) / 2;

    rows.forEach((r, idx) => {
      const c = idx % cols;
      const rw = Math.floor(idx / cols);
      const x = padX + c * (cellW + gap);
      const y = startY + rw * (cellH + gap);
      const targetSlide = idx + 2; // Slide 1 is board

      board.addShape({
        type: isFruit ? 'ellipse' : shapeType(theme),
        x, y, w: cellW, h: cellH,
        fill: BOX_PALETTE[idx % BOX_PALETTE.length],
        text: `${iconChar}\n${prefixLabel} ${idx + 1}`,
        fontSize: Math.round((cellH > 95 ? 22 : 17) * theme.big),
        bold: true, color: 'FFFFFF', shadow: true,
        jumpSlide: targetSlide,
        name: `Tile_${idx + 1}`
      });

      // Question slide
      const qs = deck.addSlide();
      addHeader(qs, theme, title, `${prefixLabel} ${idx + 1}`);

      qs.addShape({
        type: shapeType(theme), x: 48, y: 92, w: 864, h: 170,
        fill: theme.card, line: theme.primary, lineW: 2.5,
        text: r[0] || '', fontSize: Math.round(26 * theme.big), bold: true,
        color: theme.text, shadow: true, marginX: 24, name: 'QCard'
      });

      const reward = r[2] ? `\n🎁 ${r[2]}` : '';
      const ansCard = qs.addShape({
        type: shapeType(theme), x: 48, y: 286, w: 864, h: 120,
        fill: theme.good, text: `${L.answerLabel} ${r[1] || ''}${reward}`,
        fontSize: Math.round(24 * theme.big), bold: true, color: 'FFFFFF', shadow: true,
        name: 'AnsCard'
      });

      const btnShow = qs.addShape({
        type: shapeType(theme), x: 240, y: 428, w: 230, h: 56,
        fill: theme.accent, text: L.showAns,
        fontSize: 19, bold: true, color: 'FFFFFF', shadow: true, name: 'BtnShow'
      });
      qs.addTrigger(btnShow, ansCard, 'entr', 350);

      qs.addShape({
        type: shapeType(theme), x: 494, y: 428, w: 230, h: 56,
        fill: theme.primary, text: L.backBoard,
        fontSize: 19, bold: true, color: theme.onPrimary, shadow: true,
        jumpSlide: 1, name: 'BtnBack'
      });
    });

    addFooterHint(board, theme, L.boardHint);
  }

  function buildBangDiem(deck, cfg) {
    const { theme, L, title, rows } = cfg;
    // Group by category (col 0)
    const cats = [];
    const catMap = new Map();
    rows.forEach((r) => {
      const cat = String(r[0] || 'Chung').trim();
      if (!catMap.has(cat)) { catMap.set(cat, []); cats.push(cat); }
      catMap.get(cat).push(r);
    });

    const board = deck.addSlide();
    addHeader(board, theme, title, `${cats.length} chủ đề`);

    const cols = cats.length;
    const maxRows = Math.max(...cats.map((c) => catMap.get(c).length));
    const padX = 36, gap = 14;
    const colW = (960 - padX * 2 - gap * (cols - 1)) / cols;
    const headerH = 54;
    const cellH = Math.min(92, (345 - gap * (maxRows - 1)) / Math.max(1, maxRows));

    let nextSlideNum = 2;
    cats.forEach((cat, ci) => {
      const x = padX + ci * (colW + gap);
      board.addShape({
        type: shapeType(theme), x, y: 80, w: colW, h: headerH,
        fill: theme.primary, text: cat,
        fontSize: Math.min(20, Math.round(18 * theme.big)), bold: true,
        color: theme.onPrimary, shadow: true, name: `Cat_${ci}`
      });

      const items = catMap.get(cat);
      items.forEach((r, ri) => {
        const y = 80 + headerH + 14 + ri * (cellH + gap);
        const pts = String(r[1] || ((ri + 1) * 100));
        const targetSlide = nextSlideNum++;

        board.addShape({
          type: shapeType(theme), x, y, w: colW, h: cellH,
          fill: BOX_PALETTE[ci % BOX_PALETTE.length],
          text: pts, fontSize: Math.round(28 * theme.big), bold: true,
          color: 'FFFFFF', shadow: true, jumpSlide: targetSlide,
          name: `Cell_${ci}_${ri}`
        });

        const qs = deck.addSlide();
        addHeader(qs, theme, `${cat} — ${pts}`, title);
        qs.addShape({
          type: shapeType(theme), x: 48, y: 92, w: 864, h: 175,
          fill: theme.card, line: theme.primary, lineW: 2.5,
          text: r[2] || '', fontSize: Math.round(26 * theme.big), bold: true,
          color: theme.text, shadow: true, marginX: 24, name: 'QCard'
        });
        const ansId = qs.addShape({
          type: shapeType(theme), x: 48, y: 290, w: 864, h: 112,
          fill: theme.good, text: `${L.answerLabel} ${r[3] || ''}`,
          fontSize: Math.round(24 * theme.big), bold: true, color: 'FFFFFF', shadow: true,
          name: 'AnsCard'
        });
        const btnShow = qs.addShape({
          type: shapeType(theme), x: 240, y: 426, w: 230, h: 56,
          fill: theme.accent, text: L.showAns,
          fontSize: 19, bold: true, color: 'FFFFFF', shadow: true, name: 'BtnShow'
        });
        qs.addTrigger(btnShow, ansId, 'entr', 350);
        qs.addShape({
          type: shapeType(theme), x: 494, y: 426, w: 230, h: 56,
          fill: theme.primary, text: L.backBoard,
          fontSize: 19, bold: true, color: theme.onPrimary, shadow: true,
          jumpSlide: 1, name: 'BtnBack'
        });
      });
    });

    addFooterHint(board, theme, L.boardHint);
  }

  function buildLatThe(deck, cfg) {
    const { theme, L, title, rows } = cfg;
    const s = deck.addSlide();
    addHeader(s, theme, title, `${rows.length} cặp`);

    const cards = [];
    rows.forEach((r, idx) => {
      cards.push({ text: r[0] || '', pair: idx });
      cards.push({ text: r[1] || '', pair: idx });
    });
    const deckCards = shuffle(cards);
    const n = deckCards.length;
    const cols = n <= 6 ? 3 : n <= 12 ? 4 : n <= 16 ? 4 : 5;
    const numRows = Math.ceil(n / cols);
    const padX = 44, padY = 82, gap = 14;
    const cellW = (960 - padX * 2 - gap * (cols - 1)) / cols;
    const cellH = (412 - gap * (numRows - 1)) / numRows;

    deckCards.forEach((c, idx) => {
      const col = idx % cols;
      const rw = Math.floor(idx / cols);
      const x = padX + col * (cellW + gap);
      const y = padY + rw * (cellH + gap);

      // Underneath content card
      const backId = s.addShape({
        type: shapeType(theme), x, y, w: cellW, h: cellH,
        fill: theme.card, line: BOX_PALETTE[c.pair % BOX_PALETTE.length], lineW: 3,
        text: c.text, fontSize: Math.min(22, Math.round(18 * theme.big)), bold: true,
        color: theme.text, shadow: true, name: `Content_${idx + 1}`
      });

      // Cover card (click to fade out & reveal content; click content to bring cover back!)
      const coverId = s.addShape({
        type: shapeType(theme), x, y, w: cellW, h: cellH,
        fill: theme.primary, text: String(idx + 1),
        fontSize: Math.round(30 * theme.big), bold: true,
        color: theme.onPrimary, shadow: true, name: `Cover_${idx + 1}`
      });
      s.addTrigger(coverId, coverId, 'exit', 300);
      s.addTrigger(backId, coverId, 'entr', 300);
    });

    addFooterHint(s, theme, 'Bấm thẻ số để lật mở • Bấm lại vào nội dung để úp thẻ');
  }

  function buildOChu(deck, cfg) {
    const { theme, L, title, rows } = cfg;
    const s = deck.addSlide();
    addHeader(s, theme, title, `${rows.length} hàng`);

    const words = rows.map((r) => String(r[0] || '').replace(/\s+/g, '').toUpperCase());
    const maxLen = Math.max(4, ...words.map((w) => Array.from(w).length));
    const n = rows.length;

    const leftGridW = 540;
    const cellSize = Math.min(46, Math.floor((leftGridW - 60) / maxLen), Math.floor(390 / Math.max(1, n)) - 8);
    const gap = 5;
    const startY = 86 + Math.max(0, (390 - n * (cellSize + gap)) / 2);

    rows.forEach((r, ri) => {
      const y = startY + ri * (cellSize + gap);
      // Row number trigger button
      const numBtn = s.addShape({
        type: 'ellipse', x: 24, y: y + 2, w: cellSize - 4, h: cellSize - 4,
        fill: theme.accent, text: String(ri + 1),
        fontSize: Math.max(13, Math.round(cellSize * 0.42)), bold: true, color: 'FFFFFF',
        name: `RowBtn_${ri + 1}`
      });

      const chars = Array.from(words[ri]);
      chars.forEach((ch, ci) => {
        const x = 32 + cellSize + ci * (cellSize + gap);
        // Empty box background
        s.addShape({
          type: 'roundRect', x, y, w: cellSize, h: cellSize,
          fill: theme.card, line: theme.primary, lineW: 1.8, radius: 0.12,
          name: `Box_${ri}_${ci}`
        });
        // Letter shape (hidden until row button clicked!)
        const letterId = s.addShape({
          type: 'roundRect', x, y, w: cellSize, h: cellSize,
          fill: ci === 0 ? theme.good : theme.primary, radius: 0.12,
          text: ch, fontSize: Math.max(14, Math.round(cellSize * 0.52)), bold: true,
          color: ci === 0 ? 'FFFFFF' : theme.onPrimary,
          name: `Char_${ri}_${ci}`
        });
        s.addTrigger(numBtn, letterId, 'entr', 250);
      });

      // Clue box on the right
      s.addShape({
        type: shapeType(theme), x: 585, y, w: 350, h: cellSize,
        fill: theme.card, line: theme.accent, lineW: 1.2,
        text: `${ri + 1}. ${r[1] || ''}`,
        fontSize: Math.min(15, Math.max(11, Math.round(cellSize * 0.34))),
        color: theme.text, align: 'l', marginX: 10,
        name: `Clue_${ri + 1}`
      });
    });

    addFooterHint(s, theme, L.crosswordHint);
  }

  function buildManhGhep(deck, cfg) {
    const { theme, L, title, rows, secretText, imageDataUrl } = cfg;
    const s = deck.addSlide();
    addHeader(s, theme, title, `${rows.length} mảnh ghép`);

    const bx = 56, by = 82, bw = 540, bh = 408;

    // Background secret reveal (image or big text)
    s.addShape({
      type: shapeType(theme), x: bx, y: by, w: bw, h: bh,
      fill: theme.card, line: theme.primary, lineW: 3,
      text: imageDataUrl ? '' : (secretText || 'BÍ MẬT!'),
      fontSize: 40, bold: true, color: theme.primary, shadow: true, name: 'SecretBg'
    });
    if (imageDataUrl) {
      s.addImage({ dataUrl: imageDataUrl, x: bx + 6, y: by + 6, w: bw - 12, h: bh - 12, name: 'SecretPic' });
    }

    // Cover tiles
    const n = Math.max(4, Math.min(9, rows.length));
    const cols = n <= 4 ? 2 : 3;
    const numRows = Math.ceil(n / cols);
    const tw = bw / cols;
    const th = bh / numRows;

    for (let i = 0; i < n; i++) {
      const c = i % cols;
      const rw = Math.floor(i / cols);
      const tileId = s.addShape({
        type: 'rect', x: bx + c * tw, y: by + rw * th, w: tw, h: th,
        fill: BOX_PALETTE[i % BOX_PALETTE.length], line: 'FFFFFF', lineW: 2.5,
        text: String(i + 1), fontSize: 36, bold: true, color: 'FFFFFF',
        name: `PuzzleTile_${i + 1}`
      });
      s.addTrigger(tileId, tileId, 'exit', 400);
    }

    // Right panel: list of questions
    const listText = rows.slice(0, n).map((r, i) => `${i + 1}. ${r[0] || ''}`).join('\n');
    s.addShape({
      type: shapeType(theme), x: 616, y: by, w: 300, h: 336,
      fill: theme.card, line: theme.accent, lineW: 2,
      text: listText, fontSize: 15, color: theme.text,
      align: 'l', valign: 't', marginX: 14, marginY: 14, shadow: true,
      name: 'PuzzleQuestions'
    });

    // Reveal secret text button
    const btnRev = s.addShape({
      type: shapeType(theme), x: 616, y: 432, w: 300, h: 58,
      fill: theme.good, text: L.showAns,
      fontSize: 18, bold: true, color: 'FFFFFF', shadow: true, name: 'BtnRevealSecret'
    });
    const ansBox = s.addShape({
      type: shapeType(theme), x: 616, y: 432, w: 300, h: 58,
      fill: theme.primary, text: secretText || rows.map((r, i) => `${i + 1}:${r[1] || ''}`).join(' • '),
      fontSize: 16, bold: true, color: theme.onPrimary, name: 'SecretLabel'
    });
    s.addTrigger(btnRev, ansBox, 'entr', 300);

    addFooterHint(s, theme, L.puzzleHint);
  }

  function buildTheGhiNho(deck, cfg) {
    const { theme, L, title, rows } = cfg;
    rows.forEach((r, idx) => {
      const s = deck.addSlide();
      addHeader(s, theme, title, `${idx + 1}/${rows.length}`);

      const frontId = s.addShape({
        type: shapeType(theme), x: 90, y: 100, w: 780, h: 178,
        fill: theme.card, line: theme.primary, lineW: 3,
        text: r[0] || '', fontSize: Math.round(30 * theme.big), bold: true,
        color: theme.text, shadow: true, marginX: 28, name: 'FlashFront'
      });

      const backId = s.addShape({
        type: shapeType(theme), x: 90, y: 302, w: 780, h: 178,
        fill: theme.accent, text: r[1] || '',
        fontSize: Math.round(28 * theme.big), bold: true,
        color: 'FFFFFF', shadow: true, marginX: 28, name: 'FlashBack'
      });

      s.addTrigger(frontId, backId, 'entr', 350);
      addFooterHint(s, theme, L.flipHint);
    });
  }

  function buildHaiThat(deck, cfg) {
    const { theme, L, title, rows } = cfg;
    rows.forEach((r, idx) => {
      const s = deck.addSlide();
      addHeader(s, theme, title, `${L.question} ${idx + 1}/${rows.length}`);

      const lieIdx = Math.max(0, Math.min(2, (parseInt(r[3], 10) || 1) - 1));
      const explain = r[4] ? `\n${r[4]}` : '';

      const expId = s.addShape({
        type: shapeType(theme), x: 48, y: 416, w: 864, h: 80,
        fill: theme.good, text: `★ ${L.factFalse}: #${lieIdx + 1}${explain}`,
        fontSize: 18, bold: true, color: 'FFFFFF', shadow: true, name: 'LieExplain'
      });

      for (let i = 0; i < 3; i++) {
        const y = 88 + i * 104;
        const cardId = s.addShape({
          type: shapeType(theme), x: 48, y, w: 864, h: 88,
          fill: theme.card, line: theme.primary, lineW: 2,
          text: `${i + 1}.  ${r[i] || ''}`,
          fontSize: Math.round(20 * theme.big), bold: true,
          color: theme.text, align: 'l', marginX: 22, shadow: true,
          name: `Fact_${i + 1}`
        });
        const isLie = (i === lieIdx);
        const badgeId = s.addShape({
          type: shapeType(theme), x: 752, y: y + 18, w: 146, h: 52,
          fill: isLie ? theme.bad : theme.good,
          text: isLie ? L.factFalse : L.factTrue,
          fontSize: 15, bold: true, color: 'FFFFFF', name: `Tag_${i + 1}`
        });
        s.addTrigger(cardId, badgeId, 'entr', 300);
        if (isLie) s.addTrigger(cardId, expId, 'entr', 350);
      }

      addFooterHint(s, theme, L.hint);
    });
  }

  function generateDeck(options) {
    const { Deck } = global.PptxEngine;
    const deck = new Deck();
    const theme = THEMES[options.themeId] || THEMES.vui_nhon;
    const L = LANG[options.lang === 'en' ? 'en' : 'vi'];
    const cfg = {
      theme, L,
      title: (options.title || 'Trò chơi lớp học').trim(),
      rows: (options.rows || []).filter((r) => r.some((c) => String(c || '').trim() !== '')),
      secretText: options.secretText || '',
      imageDataUrl: options.imageDataUrl || ''
    };
    if (cfg.rows.length === 0) throw new Error('Bảng dữ liệu đang trống, hãy nhập ít nhất 1 dòng.');

    switch (options.gameId) {
      case 'LOAITRU': buildLoaiTru(deck, cfg); break;
      case 'DUNGSAI': buildDungSai(deck, cfg); break;
      case 'HOPQUA': buildBoardWithQuestions(deck, cfg, '🎁', L.giftPrefix, false); break;
      case 'HAIQUA': buildBoardWithQuestions(deck, cfg, '🍎', L.fruitPrefix, true); break;
      case 'BANGDIEM': buildBangDiem(deck, cfg); break;
      case 'LATTHE': buildLatThe(deck, cfg); break;
      case 'OCHU': buildOChu(deck, cfg); break;
      case 'MANHGHEP': buildManhGhep(deck, cfg); break;
      case 'THEGHINHO': buildTheGhiNho(deck, cfg); break;
      case 'HAITHAT': buildHaiThat(deck, cfg); break;
      default: throw new Error('Chưa hỗ trợ trò chơi: ' + options.gameId);
    }
    return deck;
  }

  global.ClassroomGames = { THEMES, GAMES, generateDeck };
})(typeof window !== 'undefined' ? window : globalThis);
