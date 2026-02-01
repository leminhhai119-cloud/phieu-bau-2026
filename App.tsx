
import React, { useState, useCallback, useRef, useEffect } from 'react';
import * as XLSX from 'xlsx';
import { OwnerInfo } from './types';
import BallotCard from './components/BallotCard';
import { exportToWord } from './services/documentService';

const App: React.FC = () => {
  const [owners, setOwners] = useState<OwnerInfo[]>([]);
  const [isProcessing, setIsProcessing] = useState(false);
  const [qrDataUrls, setQrDataUrls] = useState<Record<string, string>>({});
  const [isEmbedded, setIsEmbedded] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);

  // Phát hiện xem app có đang được nhúng trong iframe (như Google Sites) không
  useEffect(() => {
    try {
      setIsEmbedded(window.self !== window.top);
    } catch (e) {
      setIsEmbedded(true);
    }
  }, []);

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setIsProcessing(true);
    const reader = new FileReader();

    reader.onload = (evt) => {
      try {
        const bstr = evt.target?.result;
        const workbook = XLSX.read(bstr, { type: 'binary' });
        const sheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[sheetName];
        const data = XLSX.utils.sheet_to_json<any[]>(worksheet, { header: 1 });

        // Skip header if exists, expected Columns: Col 2: Apartment, Col 3: Area, Col 4: Owner Name
        const parsedOwners: OwnerInfo[] = data
          .slice(1) 
          .filter(row => row[1] && row[2] && row[3])
          .map((row, index) => ({
            id: `owner-${index}`,
            apartment: String(row[1]).trim(),
            area: String(row[2]).trim(),
            ownerName: String(row[3]).trim(),
          }));

        setOwners(parsedOwners);
      } catch (error) {
        console.error("Error parsing file:", error);
        alert("Có lỗi khi đọc file. Vui lòng kiểm tra lại định dạng.");
      } finally {
        setIsProcessing(false);
      }
    };

    reader.readAsBinaryString(file);
  };

  const handleQRGenerated = useCallback((id: string, dataUrl: string) => {
    setQrDataUrls(prev => ({ ...prev, [id]: dataUrl }));
  }, []);

  const handleExport = async () => {
    if (owners.length === 0) return;
    
    const qrList = owners.map(o => qrDataUrls[o.id]);
    if (qrList.some(qr => !qr)) {
      alert("Đang tạo mã QR, vui lòng đợi trong giây lát...");
      return;
    }

    try {
      await exportToWord(owners, qrList);
    } catch (err) {
      console.error(err);
      alert("Lỗi khi xuất file Word.");
    }
  };

  return (
    <div className={`max-w-6xl mx-auto px-4 ${isEmbedded ? 'py-4' : 'py-12'}`}>
      {/* Header Section - Thu nhỏ khi nhúng */}
      <header className={`text-center ${isEmbedded ? 'mb-6' : 'mb-12'}`}>
        <h1 className={`${isEmbedded ? 'text-2xl' : 'text-4xl'} font-extrabold text-slate-900 mb-2 tracking-tight transition-all`}>
          Quản Lý Phiếu Hội Nghị 2026
        </h1>
        <p className={`${isEmbedded ? 'text-sm' : 'text-lg'} text-slate-600 max-w-2xl mx-auto`}>
          Tải lên danh sách để tự động tạo phiếu dự và biểu quyết có mã QR.
        </p>
      </header>

      {/* Control Panel */}
      <div className={`bg-white rounded-2xl shadow-xl border border-slate-100 transition-all ${isEmbedded ? 'p-4 mb-6' : 'p-8 mb-10'}`}>
        <div className="grid grid-cols-1 md:grid-cols-2 gap-6 items-start">
          <div className="space-y-3">
            <h3 className="text-lg font-bold text-slate-800 flex items-center">
              <i className="fas fa-file-import mr-2 text-indigo-500"></i>
              Bước 1: Tải lên danh sách
            </h3>
            <div 
              onClick={() => fileInputRef.current?.click()}
              className={`cursor-pointer border-2 border-dashed border-indigo-200 hover:border-indigo-400 hover:bg-indigo-50 transition-all rounded-xl flex flex-col items-center justify-center bg-slate-50 ${isEmbedded ? 'p-4' : 'p-6'}`}
            >
              <i className={`${isEmbedded ? 'text-xl' : 'text-3xl'} text-indigo-400 mb-2`}></i>
              <span className="text-indigo-600 font-semibold text-sm">Chọn file Excel</span>
              <input 
                type="file" 
                ref={fileInputRef} 
                onChange={handleFileUpload} 
                className="hidden" 
                accept=".xlsx, .xls, .csv"
              />
            </div>
          </div>

          <div className="space-y-3">
            <h3 className="text-lg font-bold text-slate-800 flex items-center">
              <i className="fas fa-file-word mr-2 text-blue-500"></i>
              Bước 2: Xuất file in ấn
            </h3>
            <button 
              disabled={owners.length === 0 || isProcessing}
              onClick={handleExport}
              className={`w-full py-4 px-6 rounded-xl font-bold text-white shadow-lg transition-all flex items-center justify-center space-x-3 ${
                owners.length === 0 ? 'bg-slate-300 cursor-not-allowed' : 'bg-gradient-to-r from-blue-600 to-indigo-600 hover:from-blue-700 hover:to-indigo-700 active:scale-95'
              }`}
            >
              <i className="fas fa-file-word text-xl"></i>
              <span>TẢI FILE WORD (.DOCX)</span>
            </button>
            {owners.length > 0 && (
              <p className="text-center text-xs text-green-600 font-medium">
                Sẵn sàng tạo {owners.length} phiếu
              </p>
            )}
          </div>
        </div>
      </div>

      {/* Hidden QR Generator */}
      <div className="hidden">
        {owners.map((owner) => (
          <BallotCard 
            key={owner.id} 
            owner={owner} 
            onQRGenerated={(dataUrl) => handleQRGenerated(owner.id, dataUrl)} 
          />
        ))}
      </div>

      {/* Empty State */}
      {owners.length === 0 && !isProcessing && (
        <div className={`text-center bg-white rounded-3xl border border-dashed border-slate-200 ${isEmbedded ? 'py-10' : 'py-20'}`}>
          <div className="bg-slate-50 w-16 h-16 rounded-full flex items-center justify-center mx-auto mb-4">
            <i className="fas fa-file-invoice text-2xl text-slate-300"></i>
          </div>
          <h4 className="text-lg font-semibold text-slate-800 mb-1">Chưa có dữ liệu</h4>
          <p className="text-sm text-slate-400 px-4">Vui lòng tải lên file danh sách để bắt đầu.</p>
        </div>
      )}

      {/* Loading Overlay */}
      {isProcessing && (
        <div className="fixed inset-0 bg-slate-900/40 backdrop-blur-sm flex items-center justify-center z-50">
          <div className="bg-white p-6 rounded-2xl shadow-2xl flex flex-col items-center">
            <div className="animate-spin rounded-full h-10 w-10 border-4 border-indigo-500 border-t-transparent mb-3"></div>
            <p className="text-slate-700 font-medium text-sm">Đang xử lý...</p>
          </div>
        </div>
      )}

      {/* Floating Action Button - Ẩn khi nhúng nếu cảm thấy vướng, hoặc giữ lại thu nhỏ */}
      {!isEmbedded && (
        <div className="fixed bottom-8 right-8">
          <button 
            onClick={() => window.scrollTo({ top: 0, behavior: 'smooth' })}
            className="w-12 h-12 bg-white text-slate-600 rounded-full shadow-lg border border-slate-100 flex items-center justify-center hover:bg-slate-50 transition-transform active:scale-90"
            title="Lên đầu trang"
          >
            <i className="fas fa-arrow-up text-lg"></i>
          </button>
        </div>
      )}
    </div>
  );
};

export default App;
