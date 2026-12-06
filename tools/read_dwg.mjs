// Đọc file DWG (không cần AutoCAD) và xuất ra JSON để đối chiếu khối lượng.
// Cách dùng:  node tools/read_dwg.mjs "duong/dan/ban-ve.dwg" ket-qua.json
// Cần cài trước:  npm install   (trong thư mục tools)
import { Dwg_File_Type, LibreDwg } from '@mlightcad/libredwg-web';
import fs from 'fs';

const [, , dwgPath, outPath] = process.argv;
if (!dwgPath || !outPath) {
  console.error('Cách dùng: node read_dwg.mjs <ban-ve.dwg> <ket-qua.json>');
  process.exit(1);
}

const t0 = Date.now();
const lib = await LibreDwg.create();
const dwg = lib.dwg_read_data(fs.readFileSync(dwgPath), Dwg_File_Type.DWG);
if (!dwg) {
  console.error('Không đọc được file DWG:', dwgPath);
  process.exit(2);
}
const db = lib.convert(dwg);
fs.writeFileSync(outPath, JSON.stringify(db, (k, v) => (typeof v === 'bigint' ? Number(v) : v)));
console.log(`Đọc xong ${db.entities.length} đối tượng trong ${((Date.now() - t0) / 1000).toFixed(1)} giây → ${outPath}`);
