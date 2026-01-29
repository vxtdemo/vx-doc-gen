
import React, { useState, ChangeEvent } from 'react';
import { Download, FileSpreadsheet, User, MapPin, Building2, CheckCircle2, AlertCircle, Loader2 } from 'lucide-react';
import { CustomerInfo, ExcelData } from './types';
import { parseExcelFile } from './services/excelParser';
import { generateAcceptanceDoc } from './services/docGenerator';

const App: React.FC = () => {
  const [customer, setCustomer] = useState<CustomerInfo>({
    customerName: '',
    representative: '',
    address: '',
  });
  const [excelData, setExcelData] = useState<ExcelData | null>(null);
  const [fileName, setFileName] = useState<string>('');
  const [isLoading, setIsLoading] = useState<boolean>(false);
  const [error, setError] = useState<string | null>(null);
  const [success, setSuccess] = useState<boolean>(false);

  const handleInputChange = (e: ChangeEvent<HTMLInputElement>) => {
    const { name, value } = e.target;
    setCustomer(prev => ({ ...prev, [name]: value }));
  };

  const handleFileChange = async (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setIsLoading(true);
    setError(null);
    setSuccess(false);
    setFileName(file.name);

    try {
      const data = await parseExcelFile(file);
      setExcelData(data);
    } catch (err: any) {
      setError(err.message || 'Lỗi khi đọc file Excel. Vui lòng kiểm tra định dạng.');
      setExcelData(null);
      setFileName('');
    } finally {
      setIsLoading(false);
    }
  };

  const handleGenerate = async () => {
    if (!customer.customerName || !customer.representative || !customer.address || !excelData) {
      setError('Vui lòng điền đầy đủ thông tin và chọn file Excel.');
      return;
    }

    setIsLoading(true);
    setError(null);
    try {
      await generateAcceptanceDoc(customer, excelData);
      setSuccess(true);
      setTimeout(() => setSuccess(false), 3000);
    } catch (err: any) {
      setError('Lỗi khi tạo file Word. Vui lòng thử lại.');
    } finally {
      setIsLoading(false);
    }
  };

  return (
    <div className="min-h-screen py-12 px-4 sm:px-6 lg:px-8 bg-slate-50">
      <div className="max-w-3xl mx-auto">
        <div className="text-center mb-10">
          <div className="inline-flex flex-col items-center justify-center mb-4">
            {/* Visual representation of the logo provided */}
            <div className="w-24 h-24 rounded-full bg-yellow-400 border-4 border-black flex flex-col items-center justify-center overflow-hidden shadow-lg relative">
               <div className="text-[10px] font-black text-black leading-tight mt-1">VAN</div>
               <div className="bg-black w-full py-1 text-white font-black text-[10px] tracking-tighter text-center my-0.5">
                  TECHNOLOGY
               </div>
               <div className="text-[10px] font-black text-black leading-tight">XUAN</div>
            </div>
            <div className="mt-2 text-[10px] font-bold italic text-gray-800">Trusted Solution Partner</div>
          </div>
          <h1 className="text-3xl font-bold text-gray-900 sm:text-4xl">
            Vạn Xuân Auto Acceptance Doc Generator
          </h1>
          <p className="mt-3 text-lg text-gray-600">
            Hệ thống tạo biên bản nghiệm thu trang thiết bị tự động.
          </p>
        </div>

        <div className="bg-white rounded-2xl shadow-xl overflow-hidden border border-gray-100">
          <div className="p-8 sm:p-10">
            <div className="space-y-6">
              {/* Customer Name */}
              <div>
                <label className="block text-sm font-semibold text-gray-700 mb-2 flex items-center">
                  <Building2 className="w-4 h-4 mr-2 text-blue-500" />
                  Tên khách hàng (Bên B)
                </label>
                <input
                  type="text"
                  name="customerName"
                  value={customer.customerName}
                  onChange={handleInputChange}
                  className="block w-full px-4 py-3 rounded-xl border border-gray-300 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 outline-none transition-all"
                  placeholder="Ví dụ: Công ty TNHH Giải pháp ABC"
                />
              </div>

              {/* Representative */}
              <div>
                <label className="block text-sm font-semibold text-gray-700 mb-2 flex items-center">
                  <User className="w-4 h-4 mr-2 text-blue-500" />
                  Người đại diện khách hàng
                </label>
                <input
                  type="text"
                  name="representative"
                  value={customer.representative}
                  onChange={handleInputChange}
                  className="block w-full px-4 py-3 rounded-xl border border-gray-300 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 outline-none transition-all"
                  placeholder="Ví dụ: Ông Nguyễn Văn A"
                />
              </div>

              {/* Address */}
              <div>
                <label className="block text-sm font-semibold text-gray-700 mb-2 flex items-center">
                  <MapPin className="w-4 h-4 mr-2 text-blue-500" />
                  Địa chỉ khách hàng
                </label>
                <input
                  type="text"
                  name="address"
                  value={customer.address}
                  onChange={handleInputChange}
                  className="block w-full px-4 py-3 rounded-xl border border-gray-300 focus:ring-2 focus:ring-blue-500 focus:border-blue-500 outline-none transition-all"
                  placeholder="Số 123, đường XYZ, Quận 1, TP. HCM"
                />
              </div>

              {/* Excel Upload */}
              <div>
                <label className="block text-sm font-semibold text-gray-700 mb-2 flex items-center">
                  <FileSpreadsheet className="w-4 h-4 mr-2 text-blue-500" />
                  Danh mục vật tư (File Excel)
                </label>
                <div className="relative">
                  <input
                    type="file"
                    id="excel-upload"
                    className="hidden"
                    accept=".xlsx, .xls"
                    onChange={handleFileChange}
                  />
                  <label
                    htmlFor="excel-upload"
                    className={`flex flex-col items-center justify-center w-full h-32 px-4 transition bg-white border-2 border-dashed rounded-xl cursor-pointer hover:border-blue-400 focus:outline-none ${
                      fileName ? 'border-blue-500 bg-blue-50' : 'border-gray-300'
                    }`}
                  >
                    <div className="flex flex-col items-center justify-center pt-5 pb-6">
                      <FileSpreadsheet className={`w-10 h-10 mb-3 ${fileName ? 'text-blue-500' : 'text-gray-400'}`} />
                      <p className="mb-2 text-sm text-gray-500">
                        <span className="font-semibold">{fileName || 'Click để tải lên file Excel'}</span>
                      </p>
                      <p className="text-xs text-gray-400">XLSX, XLS (Tối đa 10MB)</p>
                    </div>
                  </label>
                </div>
              </div>

              {/* Error/Success Messages */}
              {error && (
                <div className="p-4 bg-red-50 rounded-xl flex items-center text-red-700 border border-red-100 animate-in fade-in duration-300">
                  <AlertCircle className="w-5 h-5 mr-2 shrink-0" />
                  <span className="text-sm font-medium">{error}</span>
                </div>
              )}

              {success && (
                <div className="p-4 bg-green-50 rounded-xl flex items-center text-green-700 border border-green-100 animate-in fade-in duration-300">
                  <CheckCircle2 className="w-5 h-5 mr-2 shrink-0" />
                  <span className="text-sm font-medium">Đã tạo và tải file thành công!</span>
                </div>
              )}

              {/* Submit Button */}
              <button
                onClick={handleGenerate}
                disabled={isLoading || !excelData}
                className={`w-full flex items-center justify-center px-8 py-4 text-base font-bold text-white transition-all rounded-xl shadow-lg focus:outline-none focus:ring-2 focus:ring-blue-500 focus:ring-offset-2 ${
                  isLoading || !excelData
                    ? 'bg-gray-400 cursor-not-allowed'
                    : 'bg-blue-600 hover:bg-blue-700 hover:scale-[1.01] active:scale-[0.99]'
                }`}
              >
                {isLoading ? (
                  <>
                    <Loader2 className="w-5 h-5 mr-3 animate-spin" />
                    Đang xử lý...
                  </>
                ) : (
                  <>
                    <Download className="w-5 h-5 mr-3" />
                    Tạo & Tải Biên Bản (.docx)
                  </>
                )}
              </button>
            </div>
          </div>
          
          <div className="bg-gray-50 px-8 py-6 border-t border-gray-100">
            <div className="grid grid-cols-2 gap-4 text-xs text-gray-500">
              <div className="flex items-center">
                <div className="w-2 h-2 rounded-full bg-blue-400 mr-2"></div>
                Định dạng Landscape, Đánh số trang
              </div>
              <div className="flex items-center">
                <div className="w-2 h-2 rounded-full bg-blue-400 mr-2"></div>
                Thông tin Mr. Quế Nguyễn mặc định
              </div>
              <div className="flex items-center">
                <div className="w-2 h-2 rounded-full bg-blue-400 mr-2"></div>
                Dữ liệu bảng thuần túy từ Excel
              </div>
              <div className="flex items-center">
                <div className="w-2 h-2 rounded-full bg-blue-400 mr-2"></div>
                Ký tên & Đóng dấu (4 dòng trống)
              </div>
            </div>
          </div>
        </div>
        
        <footer className="mt-8 text-center text-gray-400 text-sm">
          &copy; {new Date().getFullYear()} Công ty Vạn Xuân. Trusted Solution Partner.
        </footer>
      </div>
    </div>
  );
};

export default App;
