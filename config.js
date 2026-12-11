/* ตั้งค่าเว็บไซต์: ใส่ลิงก์ Web app ของ Apps Script (ลงท้าย /exec) ที่ api */
window.SITE = {
  api: 'https://script.google.com/macros/s/AKfycbx-sPrCpHNrri8pxhbMTBvdL2o9gQ41z-hlK41xYujukO5_Vdu3C8Pzki2b9Qo2GP1VKg/exec',
  home: 'index.html',
  course: [
    { n: 1, unit: 'หิน', id: 'L1 ขนาดผลึก', title: 'ขนาดผลึกกับการเย็นตัวของแมกมา', ready: true },
    { n: 2, unit: 'หิน', id: 'L2 ประเภทหิน', title: 'หิน 3 ประเภท', ready: true },
    { n: 3, unit: 'หิน', id: 'L3 หินแปร', title: 'หินแปรมาจากหินอะไร', ready: true },
    { n: 4, unit: 'หิน', id: 'L4 วัฏจักรหิน', title: 'วัฏจักรหิน', ready: true },
    { n: 5, unit: 'ปิโตรเลียมและถ่านหิน', id: 'L5 การเกิดปิโตรเลียมและถ่านหิน', title: 'การเกิดปิโตรเลียมและถ่านหิน', ready: true },
    { n: 6, unit: 'ปิโตรเลียมและถ่านหิน', id: 'L6 การสำรวจ', title: 'การสำรวจปิโตรเลียมและถ่านหิน', ready: true },
    { n: 7, unit: 'ปิโตรเลียมและถ่านหิน', id: 'L7 การกลั่น', title: 'การกลั่นน้ำมันดิบ', ready: true },
    { n: 8, unit: 'ปิโตรเลียมและถ่านหิน', id: 'L8 การนำไปใช้', title: 'การนำไปใช้และผลกระทบ', ready: true },
  ],
  videos: ['videos/L1_crystal.mp4', 'videos/L2_rock_types.mp4', 'videos/L3_metamorphic.mp4', 'videos/L4_rock_cycle.mp4',
    'videos/L5_petroleum_coal_origin.mp4', 'videos/L6_exploration.mp4', 'videos/L7_refining.mp4', 'videos/L8_uses_impacts.mp4'],
};
