const express = require('express');
const cors = require('cors');
const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');

const app = express();
app.use(cors());
app.use(express.json());

const FILE_PATH = path.join(__dirname, 'assets.xlsx');
const SHEET_NAME = 'Assets';

const COLUMNS = [
  { header: 'Asset_ID', key: 'assetId', width: 18 },
  { header: 'Hostname', key: 'hostname', width: 20 },
  { header: 'Asset_Name', key: 'assetName', width: 25 },
  { header: 'Make', key: 'make', width: 18 },
  { header: 'Model', key: 'model', width: 22 },
  { header: 'Serial_No', key: 'serialNo', width: 20 },
  { header: 'Processor', key: 'processor', width: 28 },
  { header: 'RAM', key: 'ram', width: 12 },
  { header: 'ROM', key: 'rom', width: 25 },
  { header: 'Current_User', key: 'currentUser', width: 22 },
  { header: 'IP_Address', key: 'ipAddress', width: 18 },
  { header: 'Assigned_To', key: 'assignedTo', width: 22 },
  { header: 'Designation_Post', key: 'Designation', width: 25 },
  { header: 'Unit_Name', key: 'Unit', width: 18 },
  { header: 'Location', key: 'location', width: 20 },
  { header: 'Status', key: 'status', width: 15 },
  { header: 'Last_Updated', key: 'lastUpdated', width: 22 },
];

async function initExcel() {
  if (!fs.existsSync(FILE_PATH)) {
    const workbook = new ExcelJS.Workbook();
    const sheet = workbook.addWorksheet(SHEET_NAME);
    sheet.columns = COLUMNS;
    await workbook.xlsx.writeFile(FILE_PATH);
  }
}

async function readAssets() {
  await initExcel();
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(FILE_PATH);
  const sheet = workbook.getWorksheet(SHEET_NAME);
  const assets = [];

  sheet.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return;
    assets.push({
      assetId: row.getCell(1).value?.toString() || '',
      hostname: row.getCell(2).value?.toString() || '',
      assetName: row.getCell(3).value?.toString() || '',
      make: row.getCell(4).value?.toString() || '',
      model: row.getCell(5).value?.toString() || '',
      serialNo: row.getCell(6).value?.toString() || '',
      processor: row.getCell(7).value?.toString() || '',
      ram: row.getCell(8).value?.toString() || '',
      rom: row.getCell(9).value?.toString() || '',
      currentUser: row.getCell(10).value?.toString() || '',
      ipAddress: row.getCell(11).value?.toString() || '',
      assignedTo: row.getCell(12).value?.toString() || '',
      Designation: row.getCell(13).value?.toString() || '',
      Unit: row.getCell(14).value?.toString() || '',
      location: row.getCell(15).value?.toString() || '',
      status: row.getCell(16).value?.toString() || 'Active',
      lastUpdated: row.getCell(17).value?.toString() || '',
    });
  });
  return assets;
}

async function writeAssets(assets) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet(SHEET_NAME);
  sheet.columns = COLUMNS;
  assets.forEach((asset) => sheet.addRow(asset));
  await workbook.xlsx.writeFile(FILE_PATH);
}

app.get('/api/assets', async (req, res) => {
  try {
    const assets = await readAssets();
    res.json(assets);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.get('/api/assets/:id', async (req, res) => {
  try {
    const assets = await readAssets();
    const found = assets.find(
      (a) => a.assetId.toLowerCase() === req.params.id.toLowerCase()
    );
    if (!found) return res.status(404).json({ exists: false });
    res.json({ exists: true, asset: found });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/assets', async (req, res) => {
  try {
    const data = req.body;
    const assetId = data.assetId || data.serialNo || data.hostname;
    if (!assetId) return res.status(400).json({ error: 'Asset ID / Serial No is required' });

    const assets = await readAssets();
    const now = new Date().toLocaleString('en-IN');
    const index = assets.findIndex(
      (a) => a.assetId.toLowerCase() === assetId.toLowerCase()
    );

    const existing = index !== -1 ? assets[index] : {};

    const updatedRecord = {
      assetId,
      hostname: data.hostname ?? existing.hostname ?? '',
      assetName: data.assetName ?? existing.assetName ?? `${data.make || ''} ${data.model || ''}`.trim(),
      make: data.make ?? existing.make ?? '',
      model: data.model ?? existing.model ?? '',
      serialNo: data.serialNo ?? existing.serialNo ?? '',
      processor: data.processor ?? existing.processor ?? '',
      ram: data.ram ?? existing.ram ?? '',
      rom: data.rom ?? existing.rom ?? '',
      currentUser: data.currentUser ?? existing.currentUser ?? '',
      ipAddress: data.ipAddress ?? existing.ipAddress ?? '',
      assignedTo: data.assignedTo ?? existing.assignedTo ?? '',
      Designation: data.Designation ?? existing.Designation ?? '',
      Unit: data.Unit ?? existing.Unit ?? '',
      location: data.location ?? existing.location ?? '',
      status: data.status ?? existing.status ?? 'Active',
      lastUpdated: now,
    };

    if (index !== -1) {
      assets[index] = updatedRecord;
    } else {
      assets.push(updatedRecord);
    }

    await writeAssets(assets);
    res.json({ success: true, message: index !== -1 ? 'Asset Updated' : 'Asset Added', asset: updatedRecord });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.delete('/api/assets/:id', async (req, res) => {
  try {
    const assets = await readAssets();
    const filtered = assets.filter(
      (a) => a.assetId.toLowerCase() !== req.params.id.toLowerCase()
    );
    await writeAssets(filtered);
    res.json({ success: true, message: 'Asset Deleted' });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

const PORT = 5000;
initExcel().then(() => {
  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Server running on http://localhost:${PORT}`);
  });
});









// import { useState, useEffect, useRef } from 'react';
// import { Html5QrcodeScanner } from 'html5-qrcode';
// import { QRCodeCanvas } from 'qrcode.react';
// import axios from 'axios';

// const EMPTY_FORM = {
//   assetId: '',
//   assetName: '',
//   serialNo: '',
//   assignedTo: '',
//   Designation: '',
//   Unit: '',
//   location: '',
//   status: 'Active',
// };

// export default function App() {
//   const [assets, setAssets] = useState([]);
//   const [scanning, setScanning] = useState(false);
//   const [isExisting, setIsExisting] = useState(false);
//   const [statusMsg, setStatusMsg] = useState('');
//   const [form, setForm] = useState(EMPTY_FORM);

//   const scannerRef = useRef(null);

//   const fetchAssets = async () => {
//     const res = await axios.get('/api/assets');
//     setAssets(res.data);
//   };

//   useEffect(() => {
//     fetchAssets();
//   }, []);

//   // QR Scan hone par chalne wala logic
//   const handleScanSuccess = async (decodedText) => {
//     setScanning(false);
//     if (scannerRef.current) {
//       scannerRef.current.clear().catch(() => {});
//     }

//     try {
//       const res = await axios.get(`/api/assets/${encodeURIComponent(decodedText)}`);
//       if (res.data.exists) {
//         setForm(res.data.asset);
//         setIsExisting(true);
//         setStatusMsg(`Asset mila! Aap ise Edit ya Delete kar sakte hain.`);
//       }
//     } catch (err) {
//       if (err.response?.status === 404) {
//         setForm({
//           ...EMPTY_FORM,
//           assetId: decodedText,
//         });
//         setIsExisting(false);
//         setStatusMsg(`Naya QR (${decodedText})! Details bharkar Add karein.`);
//       }
//     }
//   };

//   useEffect(() => {
//     if (scanning) {
//       const scanner = new Html5QrcodeScanner(
//         'qr-reader',
//         { fps: 10, qrbox: { width: 250, height: 250 } },
//         false
//       );
//       scanner.render(handleScanSuccess, () => {});
//       scannerRef.current = scanner;
//     }
//     return () => {
//       if (scannerRef.current) {
//         scannerRef.current.clear().catch(() => {});
//       }
//     };
//   }, [scanning]);

//   const handleSubmit = async (e) => {
//     e.preventDefault();
//     const res = await axios.post('/api/assets', form);
//     setStatusMsg(res.data.message + ' — Excel Updated!');
//     setIsExisting(true);
//     fetchAssets();
//   };

//   const handleDelete = async () => {
//     if (!window.confirm(`Kya aap ${form.assetId} ko delete karna chahte hain?`)) return;
//     await axios.delete(`/api/assets/${encodeURIComponent(form.assetId)}`);
//     setStatusMsg('Asset Deleted — Excel Updated!');
//     setForm(EMPTY_FORM);
//     setIsExisting(false);
//     fetchAssets();
//   };

//   return (
//     <div className="min-h-screen bg-slate-100 p-4 md:p-8 font-sans">
//       <div className="max-w-6xl mx-auto space-y-6">
//         <header className="bg-slate-900 text-white p-5 rounded-xl shadow flex justify-between items-center">
//           <div>
//             <h1 className="text-2xl font-bold">QR Asset Tracker</h1>
//             <p className="text-slate-400 text-sm">Real-time Excel Sync</p>
//           </div>
//           <button
//             onClick={() => setScanning(!scanning)}
//             className="bg-emerald-500 hover:bg-emerald-600 text-white font-semibold px-4 py-2 rounded-lg"
//           >
//             {scanning ? 'Close Scanner' : '📷 Scan QR Code'}
//           </button>
//         </header>

//         {/* QR Scanner Box */}
//         {scanning && (
//           <div className="bg-white p-4 rounded-xl shadow">
//             <div id="qr-reader" className="max-w-md mx-auto"></div>
//           </div>
//         )}

//         {statusMsg && (
//           <div className="bg-blue-50 border-l-4 border-blue-600 text-blue-800 p-3 rounded">
//             {statusMsg}
//           </div>
//         )}

//         {/* Add / Edit Form + Live QR Preview */}
//         <div className="grid md:grid-cols-3 gap-6">
//           <form onSubmit={handleSubmit} className="md:col-span-2 bg-white p-6 rounded-xl shadow space-y-4">
//             <h2 className="text-lg font-bold text-slate-800">
//               {isExisting ? 'Edit Asset Details' : 'Add New Asset'}
//             </h2>
//             <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
//               <input
//                 type="text"
//                 placeholder="Asset ID (e.g. LAP-001)"
//                 required
//                 value={form.assetId}
//                 onChange={(e) => setForm({ ...form, assetId: e.target.value })}
//                 className="border p-2.5 rounded-lg"
//               />
//               <input
//                 type="text"
//                 placeholder="Asset Name (e.g. Dell Latitude 3410)"
//                 required
//                 value={form.assetName}
//                 onChange={(e) => setForm({ ...form, assetName: e.target.value })}
//                 className="border p-2.5 rounded-lg"
//               />
//               <input
//                 type="text"
//                 placeholder="Serial Number"
//                 value={form.serialNo}
//                 onChange={(e) => setForm({ ...form, serialNo: e.target.value })}
//                 className="border p-2.5 rounded-lg"
//               />
//               <input
//                 type="text"
//                 placeholder="Assigned To (Employee Name)"
//                 value={form.assignedTo}
//                 onChange={(e) => setForm({ ...form, assignedTo: e.target.value })}
//                 className="border p-2.5 rounded-lg"
//               />
//               <input
//                 type="text"
//                 placeholder="Designation / Post"
//                 value={form.Designation}
//                 onChange={(e) => setForm({ ...form, Designation: e.target.value })}
//                 className="border p-2.5 rounded-lg"
//               />
//               <input
//                 type="text"
//                 placeholder="Unit Name"
//                 value={form.Unit}
//                 onChange={(e) => setForm({ ...form, Unit: e.target.value })}
//                 className="border p-2.5 rounded-lg"
//               />
//               <input
//                 type="text"
//                 placeholder="Location / Department"
//                 value={form.location}
//                 onChange={(e) => setForm({ ...form, location: e.target.value })}
//                 className="border p-2.5 rounded-lg"
//               />
//               <select
//                 value={form.status}
//                 onChange={(e) => setForm({ ...form, status: e.target.value })}
//                 className="border p-2.5 rounded-lg"
//               >
//                 <option value="Active">Active</option>
//                 <option value="In Repair">In Repair</option>
//                 <option value="Spare">Spare</option>
//                 <option value="Retired">Retired</option>
//               </select>
//             </div>

//             <div className="flex gap-3 pt-2">
//               <button
//                 type="submit"
//                 className="bg-blue-600 hover:bg-blue-700 text-white px-5 py-2.5 rounded-lg font-medium"
//               >
//                 {isExisting ? 'Update Excel' : 'Save to Excel'}
//               </button>
//               {isExisting && (
//                 <button
//                   type="button"
//                   onClick={handleDelete}
//                   className="bg-red-600 hover:bg-red-700 text-white px-5 py-2.5 rounded-lg font-medium"
//                 >
//                   Delete Asset
//                 </button>
//               )}
//               <button
//                 type="button"
//                 onClick={() => {
//                   setForm(EMPTY_FORM);
//                   setIsExisting(false);
//                   setStatusMsg('');
//                 }}
//                 className="bg-slate-200 text-slate-700 px-4 py-2.5 rounded-lg"
//               >
//                 Clear
//               </button>
//             </div>
//           </form>

//           {/* QR Code Generator Card */}
//           <div className="bg-white p-6 rounded-xl shadow flex flex-col items-center justify-center text-center">
//             <h3 className="font-semibold text-slate-700 mb-3">Asset QR Sticker</h3>
//             {form.assetId ? (
//               <>
//                 <QRCodeCanvas value={form.assetId} size={160} />
//                 <p className="mt-2 font-mono font-bold text-slate-800">{form.assetId}</p>
//                 <p className="text-xs text-slate-500 mt-1">Right-click karke save/print karein</p>
//               </>
//             ) : (
//               <p className="text-sm text-slate-400">Asset ID likhte hi QR code yahan dikhega</p>
//             )}
//           </div>
//         </div>

//         {/* Excel Live Table */}
//         <div className="bg-white p-6 rounded-xl shadow overflow-x-auto">
//           <h2 className="text-lg font-bold text-slate-800 mb-4">
//             Excel Records ({assets.length})
//           </h2>
//           <table className="w-full text-left border-collapse text-sm">
//             <thead>
//               <tr className="border-b bg-slate-50 text-slate-600">
//                 <th className="p-3">Asset ID</th>
//                 <th className="p-3">Asset Name</th>
//                 <th className="p-3">Serial No</th>
//                 <th className="p-3">Assigned To</th>
//                 <th className="p-3">Designation Post</th>
//                 <th className="p-3">Unit Name</th>
//                 <th className="p-3">Location</th>
//                 <th className="p-3">Status</th>
//                 <th className="p-3">Last Updated</th>
//               </tr>
//             </thead>
//             <tbody>
//               {assets.map((a) => (
//                 <tr
//                   key={a.assetId}
//                   onClick={() => {
//                     setForm(a);
//                     setIsExisting(true);
//                   }}
//                   className="border-b hover:bg-blue-50 cursor-pointer"
//                 >
//                   <td className="p-3 font-mono font-semibold text-blue-700">{a.assetId}</td>
//                   <td className="p-3">{a.assetName}</td>
//                   <td className="p-3">{a.serialNo}</td>
//                   <td className="p-3">{a.assignedTo}</td>
//                   <td className="p-3">{a.Designation}</td>
//                   <td className="p-3">{a.Unit}</td>
//                   <td className="p-3">{a.location}</td>
//                   <td className="p-3">{a.status}</td>
//                   <td className="p-3 text-slate-500">{a.lastUpdated}</td>
//                 </tr>
//               ))}
//             </tbody>
//           </table>
//         </div>
//       </div>
//     </div>
//   );
// }