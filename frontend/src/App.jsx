

import { useState, useEffect, useRef } from 'react';
import { Html5QrcodeScanner } from 'html5-qrcode';
import { QRCodeCanvas } from 'qrcode.react';
import axios from 'axios';

export default function App() {
  const [assets, setAssets] = useState([]);
  const [scanning, setScanning] = useState(false);
  const [isExisting, setIsExisting] = useState(false);
  const [statusMsg, setStatusMsg] = useState('');
  const [form, setForm] = useState({
    assetId: '',
    assetName: '',
    serialNo: '',
    assignedTo: '',
    designationPost : '',
    unitName : '',
    location: '',
    status: 'Active',
  });

  const scannerRef = useRef(null);

  const fetchAssets = async () => {
    const res = await axios.get('/api/assets');
    setAssets(res.data);
  };

  useEffect(() => {
    fetchAssets();
  }, []);

  // QR Scan hone par chalne wala logic
  const handleScanSuccess = async (decodedText) => {
    setScanning(false);
    if (scannerRef.current) {
      scannerRef.current.clear().catch(() => {});
    }

    try {
      const res = await axios.get(`/api/assets/${encodeURIComponent(decodedText)}`);
      if (res.data.exists) {
        setForm(res.data.asset);
        setIsExisting(true);
        setStatusMsg(`Asset mila! Aap ise Edit ya Delete kar sakte hain.`);
      }
    } catch (err) {
      if (err.response?.status === 404) {
        setForm({
          assetId: decodedText,
          assetName: '',
          serialNo: '',
          assignedTo: '',
          designationPost : '',
          unitName : '',
          location: '',
          status: 'Active',
        });
        setIsExisting(false);
        setStatusMsg(`Naya QR (${decodedText})! Details bharkar Add karein.`);
      }
    }
  };

  useEffect(() => {
    if (scanning) {
      const scanner = new Html5QrcodeScanner(
        'qr-reader',
        { fps: 10, qrbox: { width: 250, height: 250 } },
        false
      );
      scanner.render(handleScanSuccess, () => {});
      scannerRef.current = scanner;
    }
    return () => {
      if (scannerRef.current) {
        scannerRef.current.clear().catch(() => {});
      }
    };
  }, [scanning]);

  const handleSubmit = async (e) => {
    e.preventDefault();
    const res = await axios.post('/api/assets', form);
    setStatusMsg(res.data.message + ' — Excel Updated!');
    setIsExisting(true);
    fetchAssets();
  };

  const handleDelete = async () => {
    if (!window.confirm(`Kya aap ${form.assetId} ko delete karna chahte hain?`)) return;
    await axios.delete(`/api/assets/${encodeURIComponent(form.assetId)}`);
    setStatusMsg('Asset Deleted — Excel Updated!');
    setForm({ assetId: '', assetName: '', serialNo: '', assignedTo: '', Designation: '',
    Unit : '', location: '', status: 'Active' });
    setIsExisting(false);
    fetchAssets();
  };

  return (
    <div className="min-h-screen bg-slate-100 p-4 md:p-8 font-sans">
      <div className="max-w-5xl mx-auto space-y-6">
        <header className="bg-slate-900 text-white p-5 rounded-xl shadow flex justify-between items-center">
          <div>
            <h1 className="text-2xl font-bold">QR Asset Tracker</h1>
            <p className="text-slate-400 text-sm">Real-time Excel Sync</p>
          </div>
          <button
            onClick={() => setScanning(!scanning)}
            className="bg-emerald-500 hover:bg-emerald-600 text-white font-semibold px-4 py-2 rounded-lg"
          >
            {scanning ? 'Close Scanner' : '📷 Scan QR Code'}
          </button>
        </header>

        {/* QR Scanner Box */}
        {scanning && (
          <div className="bg-white p-4 rounded-xl shadow">
            <div id="qr-reader" className="max-w-md mx-auto"></div>
          </div>
        )}

        {statusMsg && (
          <div className="bg-blue-50 border-l-4 border-blue-600 text-blue-800 p-3 rounded">
            {statusMsg}
          </div>
        )}

        {/* Add / Edit Form + Live QR Preview */}
        <div className="grid md:grid-cols-3 gap-6">
          <form onSubmit={handleSubmit} className="md:col-span-2 bg-white p-6 rounded-xl shadow space-y-4">
            <h2 className="text-lg font-bold text-slate-800">
              {isExisting ? 'Edit Asset Details' : 'Add New Asset'}
            </h2>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
              <input
                type="text"
                placeholder="Asset ID (e.g. LAP-001)"
                required
                value={form.assetId}
                onChange={(e) => setForm({ ...form, assetId: e.target.value })}
                className="border p-2.5 rounded-lg"
              />
              <input
                type="text"
                placeholder="Asset Name (e.g. Dell Latitude 3410)"
                required
                value={form.assetName}
                onChange={(e) => setForm({ ...form, assetName: e.target.value })}
                className="border p-2.5 rounded-lg"
              />
              <input
                type="text"
                placeholder="Serial Number"
                value={form.serialNo}
                onChange={(e) => setForm({ ...form, serialNo: e.target.value })}
                className="border p-2.5 rounded-lg"
              />
              <input
                type="text"
                placeholder="Assigned To (Employee Name)"
                value={form.assignedTo}
                onChange={(e) => setForm({ ...form, assignedTo: e.target.value })}
                className="border p-2.5 rounded-lg"
              />
              <input
                type="text"
                placeholder="Designation_Post"
                value={form.Designation}
                onChange={(e) => setForm({ ...form, Designation: e.target.value })}
                className="border p-2.5 rounded-lg"
              />
              <input
                type="text"
                placeholder="Unit_Name"
                value={form.Unit}
                onChange={(e) => setForm({ ...form, Unit: e.target.value })}
                className="border p-2.5 rounded-lg"
              />
              <input
                type="text"
                placeholder="Location / Department"
                value={form.location}
                onChange={(e) => setForm({ ...form, location: e.target.value })}
                className="border p-2.5 rounded-lg"
              />
              <select
                value={form.status}
                onChange={(e) => setForm({ ...form, status: e.target.value })}
                className="border p-2.5 rounded-lg"
              >
                <option value="Active">Active</option>
                <option value="In Repair">In Repair</option>
                <option value="Spare">Spare</option>
                <option value="Retired">Retired</option>
              </select>
            </div>

            <div className="flex gap-3 pt-2">
              <button
                type="submit"
                className="bg-blue-600 hover:bg-blue-700 text-white px-5 py-2.5 rounded-lg font-medium"
              >
                {isExisting ? 'Update Excel' : 'Save to Excel'}
              </button>
              {isExisting && (
                <button
                  type="button"
                  onClick={handleDelete}
                  className="bg-red-600 hover:bg-red-700 text-white px-5 py-2.5 rounded-lg font-medium"
                >
                  Delete Asset
                </button>
              )}
              <button
                type="button"
                onClick={() => {
                  setForm({ assetId: '', assetName: '', serialNo: '', assignedTo: '', Designation: '',
                  Unit : '', location: '', status: 'Active' });
                  setIsExisting(false);
                  setStatusMsg('');
                }}
                className="bg-slate-200 text-slate-700 px-4 py-2.5 rounded-lg"
              >
                Clear
              </button>
            </div>
          </form>

          {/* QR Code Generator Card */}
          <div className="bg-white p-6 rounded-xl shadow flex flex-col items-center justify-center text-center">
            <h3 className="font-semibold text-slate-700 mb-3">Asset QR Sticker</h3>
            {form.assetId ? (
              <>
                <QRCodeCanvas value={form.assetId} size={160} />
                <p className="mt-2 font-mono font-bold text-slate-800">{form.assetId}</p>
                <p className="text-xs text-slate-500 mt-1">Right-click karke save/print karein</p>
              </>
            ) : (
              <p className="text-sm text-slate-400">Asset ID likhte hi QR code yahan dikhega</p>
            )}
          </div>
        </div>

        {/* Excel Live Table */}
        <div className="bg-white p-6 rounded-xl shadow overflow-x-auto">
          <h2 className="text-lg font-bold text-slate-800 mb-4">
            Excel Records ({assets.length})
          </h2>
          <table className="w-full text-left border-collapse text-sm">
            <thead>
              <tr className="border-b bg-slate-50 text-slate-600">
                <th className="p-3">Asset ID</th>
                <th className="p-3">Asset Name</th>
                <th className="p-3">Serial No</th>
                <th className="p-3">Assigned To</th>
                <th className="p-3">designation Post</th>
                <th className="p-3">Unit Name</th>
                <th className="p-3">Location</th>
                <th className="p-3">Status</th>
                <th className="p-3">Last Updated</th>
              </tr>
            </thead>
            <tbody>
              {assets.map((a) => (
                <tr
                  key={a.assetId}
                  onClick={() => {
                    setForm(a);
                    setIsExisting(true);
                  }}
                  className="border-b hover:bg-blue-50 cursor-pointer"
                >
                  <td className="p-3 font-mono font-semibold text-blue-700">{a.assetId}</td>
                  <td className="p-3">{a.assetName}</td>
                  <td className="p-3">{a.serialNo}</td>
                  <td className="p-3">{a.assignedTo}</td>
                  <td className="p-3">{a.Designation}</td>
                  <td className="p-3">{a.Unit}</td>
                  <td className="p-3">{a.location}</td>
                  <td className="p-3">{a.status}</td>
                  <td className="p-3 text-slate-500">{a.lastUpdated}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}