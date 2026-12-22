// Quy đổi điểm: điểm thực tế -> thang 10 (làm tròn 1 chữ số) -> điểm chữ + màu.
//   A: 8,5 – 10 · B: 7,0 – 8,4 · C: 5,5 – 6,9 · D: 4,0 – 5,4 · F: dưới 4,0
// Dùng chung cho trang sinh viên (hiện điểm chữ) và trang giáo viên (hiện điểm thang 10, tô màu theo mức).
(() => {
  const LEVELS = [
    { letter: 'A', min: 8.5, color: '#2E9E4F', name: 'xanh lá', ink: '#fff' },
    { letter: 'B', min: 7.0, color: '#8BC34A', name: 'xanh vàng', ink: '#fff' },
    { letter: 'C', min: 5.5, color: '#FFC107', name: 'vàng', ink: '#3b2f00' },
    { letter: 'D', min: 4.0, color: '#FF8C00', name: 'cam', ink: '#fff' },
    { letter: 'F', min: -Infinity, color: '#D32F2F', name: 'đỏ', ink: '#fff' },
  ];
  // score, max -> { v10, letter, color, ink, cls }
  window.gradeOf = (score, max) => {
    const m = Number(max) > 0 ? Number(max) : 10;
    const v10 = Math.round(Math.max(0, Math.min(10, (Number(score) || 0) * 10 / m)) * 10) / 10;
    const lv = LEVELS.find((l) => v10 >= l.min);
    return { v10, letter: lv.letter, color: lv.color, ink: lv.ink, cls: `gr-${lv.letter}` };
  };
  window.GRADE_LEVELS = LEVELS;
})();
