/* ============================================================
   data.js — Data penelitian dari Excel (Data penelitian.xlsx)
   25 Responden | Pretest & Posttest
   ============================================================

   Struktur kolom Excel:
   L  = Total Pengetahuan (Pretest)   [kolom 12, row 3-27]
   W  = Total Pengetahuan (Posttest)  [kolom 23, row 3-27]
   AN = Total Perilaku (Pretest)      [kolom 40, row 3-27]
   BE = Total Perilaku (Posttest)     [kolom 57, row 3-27]
============================================================ */

const RESEARCH_DATA = {
  // No. responden
  no: [1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23,24,25],

  // Total Pengetahuan Pretest (kolom L)
  // Total Pengetahuan Pretest (kolom L) — 25 responden
  pengetahuan_pretest: [9, 9, 9, 8, 4, 4, 5, 9, 8, 6, 7, 8, 4, 4, 5, 7, 5, 6, 6, 9, 4, 8, 5, 7, 3],

  // Total Pengetahuan Posttest (kolom W)
  // Total Pengetahuan Posttest (kolom W) — 25 responden (semua nilainya 10 = skor sempurna)
  pengetahuan_posttest: [10,10,10,10,10,10,10,10,10,10,10,10,10,10,10,10,10,10,10,10,10,10,10,10,10],

  // Total Perilaku Pretest (kolom AN)
  perilaku_pretest: [29, 33, 40, 35, 35, 35, 30, 32, 37, 30, 31, 33, 36, 34, 37, 30, 31, 36, 35, 36, 36, 36, 40, 30, 33],

  // Total Perilaku Posttest (kolom BE)
  // Total Perilaku Posttest (kolom BE) — 25 responden
  perilaku_posttest: [46, 45, 46, 46, 46, 47, 45, 44, 45, 47, 47, 46, 46, 42, 45, 46, 44, 43, 45, 45, 46, 47, 46, 46, 45],

  // Detailed Items (1, 2, 3...)
  pengetahuan_pretest_raw: [[1,1,1,0,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,0,1], [1,1,0,1,1,1,1,1,1,1], [1,1,1,1,1,0,1,0,1,1], [1,0,1,0,0,0,0,0,1,1], [0,1,1,0,0,0,0,1,1,0], [1,1,0,0,1,1,0,0,1,0], [1,1,1,1,1,1,1,1,0,1], [0,0,1,1,1,1,1,1,1,1], [1,1,0,1,1,0,0,1,0,1], [1,1,1,1,0,1,1,0,0,1], [1,1,1,1,0,1,1,0,1,1], [1,0,0,0,0,0,1,1,1,0], [0,0,1,0,1,1,1,1,1,0], [0,1,0,0,1,1,0,1,0,1], [1,1,1,0,1,0,0,1,1,1], [1,0,1,1,1,0,0,0,1,0], [0,1,1,0,0,1,1,0,1,1], [1,1,0,0,0,1,1,1,0,1], [1,1,1,1,1,1,1,1,0,1], [1,0,0,0,1,0,0,0,1,1], [1,1,1,1,0,1,1,1,1,0], [0,1,1,0,1,0,1,0,0,1], [1,0,0,0,1,1,1,1,1,1], [1,1,0,0,0,0,0,0,0,1]],
  pengetahuan_posttest_raw: [[1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1], [1,1,1,1,1,1,1,1,1,1]],
  perilaku_pretest_raw: [[1,3,1,1,1,3,1,1,2,1,1,1,3,3,3,3], [2,3,2,1,3,1,2,3,3,3,3,3,1,1,1,1], [3,2,2,3,3,2,1,3,3,3,3,3,3,1,2,3], [2,1,3,3,3,2,2,1,1,2,3,3,3,1,2,3], [3,2,3,1,1,1,3,2,3,1,1,2,3,3,3,3], [3,2,3,2,2,3,2,1,3,3,3,1,2,1,1,3], [2,2,1,3,1,1,3,3,3,1,3,2,1,3,3,3], [1,3,3,1,3,1,2,1,3,3,2,3,3,1,2,1], [3,3,2,3,2,3,1,3,2,2,3,3,3,1,2,1], [2,1,3,3,1,2,3,3,1,2,3,2,2,1,3,3], [3,2,2,2,3,2,1,2,1,2,1,1,2,3,1,3], [1,2,3,2,3,3,1,1,2,1,3,3,1,1,3,3], [2,2,1,2,2,3,2,3,3,3,3,1,1,2,3,3], [3,3,3,1,1,3,1,3,2,3,2,2,1,3,2,1], [3,2,2,2,2,1,3,1,3,3,3,2,3,1,3,3], [1,2,1,2,3,2,1,2,1,2,3,3,2,1,1,3], [2,2,2,3,3,3,1,1,3,3,1,3,1,1,1,1], [3,3,3,2,2,2,2,1,3,2,3,1,2,3,1,3], [2,2,2,2,3,1,2,3,3,1,3,1,3,1,3,3], [3,3,3,2,3,3,3,3,1,3,2,2,1,2,2,1], [2,2,3,3,1,1,2,2,1,3,3,3,1,3,3,3], [1,3,2,3,3,1,3,3,3,2,3,2,2,1,1,3], [3,2,3,2,2,2,2,1,3,3,2,3,3,2,3,3], [2,1,3,3,1,1,1,2,3,2,2,1,3,1,1,3], [3,3,1,1,2,3,3,1,3,2,3,2,1,1,1,3]],
  perilaku_posttest_raw: [[3,3,3,3,3,3,3,3,3,3,3,3,3,2,2,3], [3,3,3,3,3,3,3,3,3,3,3,3,3,2,2,2], [3,3,3,3,3,3,3,3,3,3,3,3,3,2,2,3], [3,3,3,3,3,3,3,3,3,3,3,3,3,2,2,3], [3,2,3,3,3,3,3,3,3,3,3,3,3,2,3,3], [3,3,3,3,3,3,3,3,3,3,3,3,3,2,3,3], [3,3,3,3,3,3,2,3,3,3,3,3,3,2,2,3], [3,3,3,3,3,3,2,3,3,3,3,3,3,2,2,2], [3,3,3,3,3,3,2,3,3,3,3,3,3,2,2,3], [3,3,3,3,3,3,3,3,3,3,3,3,3,3,2,3], [3,2,3,3,3,3,3,3,3,3,3,3,3,3,3,3], [3,2,3,3,3,3,3,3,3,3,3,3,3,2,3,3], [3,3,3,3,3,3,2,3,3,3,3,3,3,3,3,2], [3,3,2,2,3,3,2,3,2,3,3,3,3,2,3,2], [3,3,3,2,3,3,3,3,2,3,3,3,3,3,3,2], [3,3,3,2,3,3,3,3,2,3,3,3,3,3,3,3], [3,3,3,2,3,3,3,3,2,3,3,3,3,2,2,3], [3,3,2,2,3,3,3,3,3,3,3,3,3,2,2,2], [3,3,3,3,3,3,2,3,2,3,3,3,3,3,2,3], [3,3,3,3,3,3,2,3,2,3,3,3,3,3,2,3], [3,3,3,3,3,3,3,3,2,3,3,3,3,3,3,2], [3,3,3,3,3,3,3,3,3,3,3,3,3,2,3,3], [3,3,2,3,3,3,3,3,3,3,3,3,3,2,3,3], [3,3,3,3,3,3,2,3,3,3,3,3,3,3,3,2], [3,3,3,3,3,3,2,3,3,3,3,3,3,2,3,2]],

  // Dataset definitions
  datasets: {
    pngthn_pre_post: {
      label1: 'Pengetahuan Pretest',
      label2: 'Pengetahuan Posttest',
      key1: 'pengetahuan_pretest',
      key2: 'pengetahuan_posttest',
      raw1: 'pengetahuan_pretest_raw',
      raw2: 'pengetahuan_posttest_raw',
      num_items: 10,
      title: 'Pengetahuan Pretest vs Posttest',
      description: 'Perbandingan skor pengetahuan sebelum dan sesudah intervensi',
      icon: '📚',
      col1: 'Total Pre-test',
      col2: 'Total Post-test'
    },
    prlk_pre_post: {
      label1: 'Perilaku Pretest',
      label2: 'Perilaku Posttest',
      key1: 'perilaku_pretest',
      key2: 'perilaku_posttest',
      raw1: 'perilaku_pretest_raw',
      raw2: 'perilaku_posttest_raw',
      num_items: 16,
      title: 'Perilaku Pretest vs Posttest',
      description: 'Perbandingan skor perilaku sebelum dan sesudah intervensi',
      icon: '🏃',
      col1: 'Total Pre-test',
      col2: 'Total Post-test'
    },
    pre_pngthn_prlk: {
      label1: 'Pengetahuan Pretest',
      label2: 'Perilaku Pretest',
      key1: 'pengetahuan_pretest',
      key2: 'perilaku_pretest',
      title: 'Pretest: Pengetahuan vs Perilaku',
      description: 'Perbandingan skor pengetahuan vs perilaku pada pretest',
      icon: '⚖️',
      col1: 'Pengetahuan (L)',
      col2: 'Perilaku (AN)'
    },
    post_pngthn_prlk: {
      label1: 'Pengetahuan Posttest',
      label2: 'Perilaku Posttest',
      key1: 'pengetahuan_posttest',
      key2: 'perilaku_posttest',
      title: 'Posttest: Pengetahuan vs Perilaku',
      description: 'Perbandingan skor pengetahuan vs perilaku pada posttest',
      icon: '📈',
      col1: 'Pengetahuan (W)',
      col2: 'Perilaku (BE)'
    }
  }
};
