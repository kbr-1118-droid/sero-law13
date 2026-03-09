import React, { useState, useEffect, useRef, useMemo } from 'react';
import * as XLSX from 'xlsx';
import { Upload, CheckCircle, AlertCircle, Download, Copy, FileSpreadsheet } from 'lucide-react';

interface DocRow {
  court: string;
  dept: string;
  caseNo: string;
  docType: string;
  sentDate: string;
  recvDate: string;
  originalIndex: number;
}

const DEADLINE_TYPES = ['보정권고', '보정명령', '비용예납'];

const pad = (n: number) => String(n).padStart(2, '0');

const toKorDateStr = (date: Date) => {
  return `${date.getFullYear()}.${pad(date.getMonth() + 1)}.${pad(date.getDate())}`;
};

export default function App() {
  const [targetDate, setTargetDate] = useState(() => {
    const now = new Date();
    return `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}`;
  });

  const [allData, setAllData] = useState<DocRow[]>([]);
  const [fileName, setFileName] = useState<string | null>(null);
  const [isDragging, setIsDragging] = useState(false);

  const [checkedUrgent, setCheckedUrgent] = useState<Set<number>>(new Set());
  const [checkedDeadline, setCheckedDeadline] = useState<Set<number>>(new Set());

  const fileInputRef = useRef<HTMLInputElement>(null);

  const baseDate = useMemo(() => new Date(targetDate), [targetDate]);
  const d7Date = useMemo(() => {
    const d = new Date(baseDate);
    d.setDate(d.getDate() - 7);
    return d;
  }, [baseDate]);

  const todayKor = toKorDateStr(baseDate);
  const d7Kor = toKorDateStr(d7Date);

  const urgentRows = useMemo(() => allData.filter(r => r.sentDate === todayKor), [allData, todayKor]);
  const deadlineRows = useMemo(() => allData.filter(r => r.sentDate === d7Kor), [allData, d7Kor]);

  const totalRows = urgentRows.length + deadlineRows.length;
  const totalChecked = checkedUrgent.size + checkedDeadline.size;
  const isAllDone = totalRows > 0 && totalChecked === totalRows;

  useEffect(() => {
    setCheckedUrgent(new Set());
    setCheckedDeadline(new Set());
  }, [targetDate, allData]);

  const processFile = (file: File) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const data = e.target?.result;
      if (!data) return;
      const wb = XLSX.read(data, { type: 'array' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const raw = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1 });
      
      const parsedData: DocRow[] = [];
      for (let i = 1; i < raw.length; i++) {
        const r = raw[i];
        if (!r || !r[1]) continue;
        parsedData.push({
          court: r[1] || '',
          dept: r[2] || '',
          caseNo: r[3] || '',
          docType: r[4] || '',
          sentDate: String(r[5] || ''),
          recvDate: String(r[6] || ''),
          originalIndex: i,
        });
      }
      setAllData(parsedData);
      setFileName(file.name);
    };
    reader.readAsArrayBuffer(file);
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    if (e.dataTransfer.files && e.dataTransfer.files[0]) {
      processFile(e.dataTransfer.files[0]);
    }
  };

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files[0]) {
      processFile(e.target.files[0]);
    }
  };

  const toggleUrgent = (idx: number) => {
    const next = new Set(checkedUrgent);
    if (next.has(idx)) next.delete(idx);
    else next.add(idx);
    setCheckedUrgent(next);
  };

  const toggleDeadline = (idx: number) => {
    const next = new Set(checkedDeadline);
    if (next.has(idx)) next.delete(idx);
    else next.add(idx);
    setCheckedDeadline(next);
  };

  const getNoticeText = () => {
    const [, m, d] = targetDate.split('-');
    const dateLabel = `${parseInt(m)}/${parseInt(d)}`;

    let lines = [`🔴 ${dateLabel} 수령 현황`];

    if (urgentRows.length > 0) {
      lines.push('▸ 즉시 수령');
      urgentRows.forEach(r => {
        const status = r.recvDate !== '미확인' ? '✅' : '⚠️';
        lines.push(`  ${status} [${r.court}] ${r.caseNo} - ${r.docType}`);
      });
    }
    if (deadlineRows.length > 0) {
      lines.push('▸ 오늘 기한 (7일째)');
      deadlineRows.forEach(r => {
        const status = r.recvDate !== '미확인' ? '✅' : '⚠️';
        lines.push(`  ${status} [${r.court}] ${r.caseNo} - ${r.docType}`);
      });
    }
    lines.push('');
    lines.push(`총 ${totalRows}건`);
    return lines.join('\n');
  };

  const getPendingText = () => {
    const [, m, d] = targetDate.split('-');
    const dateLabel = `${parseInt(m)}/${parseInt(d)}`;
    const allRows = [...urgentRows, ...deadlineRows];
    const pending = allRows.filter(r => r.recvDate === '미확인');
    
    if (pending.length === 0) return null;

    let lines = [`🔴 ${dateLabel} 미수령 현황 (${pending.length}건)`];
    pending.forEach(r => {
      lines.push(`• [${r.court}] ${r.caseNo} - ${r.docType}`);
    });
    lines.push('');
    lines.push('⚠️ 위 건 수령 요망');
    return lines.join('\n');
  };

  const [copiedNotice, setCopiedNotice] = useState(false);
  const [copiedPending, setCopiedPending] = useState(false);

  const copyNotice = () => {
    navigator.clipboard.writeText(getNoticeText()).then(() => {
      setCopiedNotice(true);
      setTimeout(() => setCopiedNotice(false), 2000);
    });
  };

  const copyPending = () => {
    const text = getPendingText();
    if (!text) {
      alert('미수령 건이 없습니다!');
      return;
    }
    navigator.clipboard.writeText(text).then(() => {
      setCopiedPending(true);
      setTimeout(() => setCopiedPending(false), 2000);
    });
  };

  const downloadExcel = () => {
    const allRows = [...urgentRows, ...deadlineRows];
    const pending = allRows.filter(r => r.recvDate === '미확인');
    if (pending.length === 0) {
      alert('미수령 건이 없습니다!');
      return;
    }

    const [, m, d] = targetDate.split('-');
    const header = ['법원', '재판부', '사건번호', '송달문서', '발송일자', '수신일'];
    const rows = pending.map(r => [r.court, r.dept, r.caseNo, r.docType, r.sentDate, r.recvDate]);
    const csvContent = [header, ...rows]
      .map(row => row.map(cell => `"${cell}"`).join(','))
      .join('\n');
    const BOM = '\uFEFF';
    const blob = new Blob([BOM + csvContent], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `미수령_${targetDate.replace(/-/g, '')}_${pending.length}건.csv`;
    a.click();
    URL.revokeObjectURL(url);
  };

  return (
    <div className="min-h-screen bg-[#f0f4ff] text-[#111827] font-sans px-4 py-7 pb-20">
      <div className="max-w-[700px] mx-auto">
        
        {/* Header */}
        <div className="bg-gradient-to-br from-blue-700 to-blue-600 rounded-2xl p-6 mb-5 text-white flex items-center gap-4 shadow-[0_6px_24px_rgba(37,99,235,0.35)]">
          <div className="text-4xl">⚖️</div>
          <div>
            <h1 className="text-[19px] font-black tracking-tight">송달문서 수령 체크리스트</h1>
            <p className="text-xs opacity-75 mt-1">전체 송달문서 엑셀 업로드 → 수령 대상 자동 추출 → 누락 없이 체크</p>
          </div>
        </div>

        {/* Date Selector */}
        <div className="bg-white border border-[#dde3f0] rounded-2xl p-5 mb-4 shadow-sm">
          <div className="flex items-center gap-4">
            <label className="text-[13px] font-bold text-gray-500 whitespace-nowrap">📅 기준 날짜</label>
            <input 
              type="date" 
              value={targetDate}
              onChange={(e) => setTargetDate(e.target.value)}
              className="bg-[#f7f9ff] border-2 border-[#dde3f0] text-gray-900 px-3 py-2 rounded-xl font-mono text-sm font-medium cursor-pointer flex-1 focus:outline-none focus:border-blue-600 focus:ring-4 focus:ring-blue-600/10 transition-all"
            />
            <span className="text-[11px] text-gray-400 font-mono whitespace-nowrap hidden sm:inline">
              즉시: {baseDate.getMonth() + 1}/{baseDate.getDate()} 발송 · 7일기한: {d7Date.getMonth() + 1}/{d7Date.getDate()} 발송
            </span>
          </div>
        </div>

        {/* Upload Zone */}
        <div 
          className={`border-2 border-dashed rounded-2xl p-9 text-center cursor-pointer transition-all mb-4 relative shadow-sm
            ${isDragging ? 'border-blue-600 bg-blue-50' : fileName ? 'border-green-400 bg-green-50' : 'border-[#dde3f0] bg-white hover:border-blue-600 hover:bg-blue-50'}`}
          onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={handleDrop}
          onClick={() => fileInputRef.current?.click()}
        >
          <input 
            type="file" 
            ref={fileInputRef}
            accept=".xlsx,.xls" 
            onChange={handleFileChange}
            className="hidden" 
          />
          <div className="text-4xl mb-3">{fileName ? '✅' : '📂'}</div>
          <h3 className="text-[15px] font-bold mb-1">{fileName || '엑셀 파일을 드래그하거나 클릭하세요'}</h3>
          <p className="text-[13px] text-gray-500">{fileName ? `총 ${allData.length}건 불러옴` : '법원전자소송 → 전체 송달문서 → 엑셀로 저장'}</p>
          {!fileName && <div className="mt-2 text-[11px] text-gray-400 font-mono">allSdList_YYYYMMDD.xlsx</div>}
        </div>

        {/* Stats Row */}
        {allData.length > 0 && (
          <div className="flex gap-2.5 mb-4">
            <div className="flex-1 bg-white border border-[#dde3f0] rounded-xl p-3.5 text-center shadow-sm">
              <div className="text-2xl font-black font-mono leading-none mb-1 text-red-600">{urgentRows.length}</div>
              <div className="text-[10px] text-gray-500 font-medium">즉시수령</div>
            </div>
            <div className="flex-1 bg-white border border-[#dde3f0] rounded-xl p-3.5 text-center shadow-sm">
              <div className="text-2xl font-black font-mono leading-none mb-1 text-blue-600">{deadlineRows.length}</div>
              <div className="text-[10px] text-gray-500 font-medium">오늘기한(7일째)</div>
            </div>
            <div className="flex-1 bg-white border border-[#dde3f0] rounded-xl p-3.5 text-center shadow-sm">
              <div className="text-2xl font-black font-mono leading-none mb-1 text-green-600">{totalChecked}</div>
              <div className="text-[10px] text-gray-500 font-medium">체크완료</div>
            </div>
            <div className="flex-1 bg-white border border-[#dde3f0] rounded-xl p-3.5 text-center shadow-sm">
              <div className="text-2xl font-black font-mono leading-none mb-1 text-orange-600">{allData.length}</div>
              <div className="text-[10px] text-gray-500 font-medium">전체건수</div>
            </div>
          </div>
        )}

        {/* Done Banner */}
        {isAllDone && (
          <div className="bg-green-600 text-white rounded-2xl p-5 text-center mb-4 shadow-[0_4px_16px_rgba(22,163,74,0.3)] animate-in fade-in slide-in-from-top-4">
            <div className="text-3xl mb-1">🎉</div>
            <p className="text-[15px] font-bold">오늘 수령 대상 전부 완료!</p>
            <p className="text-xs opacity-85 mt-0.5">누락 없이 모두 처리되었습니다</p>
          </div>
        )}

        {/* Empty Message */}
        {allData.length > 0 && totalRows === 0 && (
          <div className="bg-green-50 border-2 border-green-400 rounded-2xl p-6 text-center shadow-sm mb-4">
            <div className="text-3xl mb-2">✅</div>
            <p className="text-sm font-bold text-green-600">해당 날짜 수령 대상이 없습니다</p>
            <p className="text-xs text-gray-500 mt-1">즉시수령({todayKor} 발송) 0건 · 7일기한({d7Kor} 발송) 0건</p>
          </div>
        )}

        {/* List Section */}
        {totalRows > 0 && (
          <div>
            {/* Urgent List */}
            {urgentRows.length > 0 && (
              <div className="mb-5">
                <div className="flex items-center gap-2.5 p-3 px-4 rounded-xl mb-2.5 text-sm font-bold bg-red-50 border-2 border-red-200 text-red-600">
                  📋 선택일 발송 전체 (수령여부 무관)
                  <span className="text-[10px] font-bold px-2 py-0.5 rounded-full ml-auto bg-red-600 text-white">{urgentRows.length}건</span>
                </div>
                <div className="mb-2.5">
                  <div className="bg-[#dde3f0] rounded-full h-1.5 overflow-hidden">
                    <div 
                      className="h-full rounded-full transition-all duration-400 ease-out bg-red-600" 
                      style={{ width: `${urgentRows.length > 0 ? Math.round((checkedUrgent.size / urgentRows.length) * 100) : 0}%` }}
                    />
                  </div>
                  <div className="text-[11px] text-gray-400 mt-1.5 text-right">{checkedUrgent.size} / {urgentRows.length} 확인완료</div>
                </div>
                <div>
                  {urgentRows.map((r, i) => {
                    const isChecked = checkedUrgent.has(i);
                    const isReceived = r.recvDate !== '미확인';
                    return (
                      <div 
                        key={i}
                        onClick={() => toggleUrgent(i)}
                        className={`bg-white border-2 rounded-xl p-3.5 mb-2 flex items-center gap-3 cursor-pointer transition-all shadow-sm select-none
                          ${isChecked ? 'border-green-400 bg-green-50 opacity-65' : 'border-[#dde3f0] hover:border-red-600 hover:bg-red-50 border-l-4 border-l-red-600'}
                          ${!isChecked && isReceived ? 'border-l-green-400 bg-[#f8fffe]' : ''}
                        `}
                      >
                        <div className={`w-5 h-5 rounded border-2 flex items-center justify-center shrink-0 text-[13px] transition-all
                          ${isChecked ? 'bg-green-600 border-green-600 text-white' : 'bg-[#f7f9ff] border-[#dde3f0]'}`}>
                          {isChecked && '✓'}
                        </div>
                        <div className="flex-1 min-w-0">
                          <div className="text-[11px] font-bold text-blue-600 mb-0.5">{r.court}</div>
                          <div className={`text-[13px] font-bold font-mono mb-0.5 ${isChecked ? 'line-through text-gray-400' : ''}`}>{r.caseNo}</div>
                          <div className={`text-xs ${isChecked ? 'line-through text-gray-400' : 'text-gray-500'}`}>{r.docType}</div>
                          <div className="text-[10px] text-gray-400 mt-1 flex gap-2 items-center">
                            <span>발송 {r.sentDate}</span>
                            {isReceived ? (
                              <span className="inline-block font-bold px-1.5 py-0.5 rounded-md bg-green-100 text-green-700">✅ 수령완료 {r.recvDate}</span>
                            ) : (
                              <span className="inline-block font-bold px-1.5 py-0.5 rounded-md bg-red-100 text-red-700">⚠️ 미수령</span>
                            )}
                          </div>
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            )}

            {/* Deadline List */}
            {deadlineRows.length > 0 && (
              <div className="mb-5">
                <div className="flex items-center gap-2.5 p-3 px-4 rounded-xl mb-2.5 text-sm font-bold bg-blue-50 border-2 border-blue-200 text-blue-600">
                  ⏰ 7일 전 발송 전체 (자동송달 기한일)
                  <span className="text-[10px] font-bold px-2 py-0.5 rounded-full ml-auto bg-blue-600 text-white">{deadlineRows.length}건</span>
                </div>
                <div className="mb-2.5">
                  <div className="bg-[#dde3f0] rounded-full h-1.5 overflow-hidden">
                    <div 
                      className="h-full rounded-full transition-all duration-400 ease-out bg-blue-600" 
                      style={{ width: `${deadlineRows.length > 0 ? Math.round((checkedDeadline.size / deadlineRows.length) * 100) : 0}%` }}
                    />
                  </div>
                  <div className="text-[11px] text-gray-400 mt-1.5 text-right">{checkedDeadline.size} / {deadlineRows.length} 확인완료</div>
                </div>
                <div>
                  {deadlineRows.map((r, i) => {
                    const isChecked = checkedDeadline.has(i);
                    const isReceived = r.recvDate !== '미확인';
                    return (
                      <div 
                        key={i}
                        onClick={() => toggleDeadline(i)}
                        className={`bg-white border-2 rounded-xl p-3.5 mb-2 flex items-center gap-3 cursor-pointer transition-all shadow-sm select-none
                          ${isChecked ? 'border-green-400 bg-green-50 opacity-65' : 'border-[#dde3f0] hover:border-blue-600 hover:bg-blue-50'}
                          ${!isChecked && isReceived ? 'border-l-4 border-l-green-400 bg-[#f8fffe]' : ''}
                        `}
                      >
                        <div className={`w-5 h-5 rounded border-2 flex items-center justify-center shrink-0 text-[13px] transition-all
                          ${isChecked ? 'bg-green-600 border-green-600 text-white' : 'bg-[#f7f9ff] border-[#dde3f0]'}`}>
                          {isChecked && '✓'}
                        </div>
                        <div className="flex-1 min-w-0">
                          <div className="text-[11px] font-bold text-blue-600 mb-0.5">{r.court}</div>
                          <div className={`text-[13px] font-bold font-mono mb-0.5 ${isChecked ? 'line-through text-gray-400' : ''}`}>{r.caseNo}</div>
                          <div className={`text-xs ${isChecked ? 'line-through text-gray-400' : 'text-gray-500'}`}>{r.docType}</div>
                          <div className="text-[10px] text-gray-400 mt-1 flex gap-2 items-center">
                            <span>발송 {r.sentDate}</span>
                            {isReceived ? (
                              <span className="inline-block font-bold px-1.5 py-0.5 rounded-md bg-green-100 text-green-700">✅ 수령완료 {r.recvDate}</span>
                            ) : (
                              <span className="inline-block font-bold px-1.5 py-0.5 rounded-md bg-red-100 text-red-700">⚠️ 미수령</span>
                            )}
                          </div>
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            )}

            {/* Notice Section */}
            <div className="mt-2">
              <div className="flex items-center justify-between mb-2 flex-wrap gap-2">
                <h3 className="text-[13px] font-bold text-gray-500">📋 잔디 공지 참고용</h3>
                <div className="flex gap-2 flex-wrap">
                  <button 
                    onClick={copyPending}
                    className={`text-white border-none rounded-lg px-3.5 py-1.5 text-xs font-bold transition-all ${copiedPending ? 'bg-orange-600' : 'bg-red-600 hover:bg-red-700'}`}
                  >
                    {copiedPending ? '✅ 복사됨!' : '⚠️ 미수령만 복사'}
                  </button>
                  <button 
                    onClick={copyNotice}
                    className={`text-white border-none rounded-lg px-3.5 py-1.5 text-xs font-bold transition-all ${copiedNotice ? 'bg-green-600' : 'bg-blue-600 hover:bg-blue-700'}`}
                  >
                    {copiedNotice ? '✅ 복사됨' : '전체 복사'}
                  </button>
                  <button 
                    onClick={downloadExcel}
                    className="bg-green-600 hover:bg-green-700 text-white border-none rounded-lg px-3.5 py-1.5 text-xs font-bold transition-all"
                  >
                    📥 미수령 엑셀
                  </button>
                </div>
              </div>
              <div className="bg-[#f7f9ff] border-2 border-[#dde3f0] rounded-xl p-4 text-[13px] leading-relaxed whitespace-pre-wrap break-keep font-mono">
                {getNoticeText()}
              </div>
            </div>

          </div>
        )}

        {/* Footer */}
        <div className="text-center mt-12 text-[11px] text-gray-400 leading-relaxed">
          새로회생 · 송달문서 누락 방지<br/>매일 아침 전체 송달문서 엑셀 다운로드 후 업로드하세요
        </div>

      </div>
    </div>
  );
}
