
import React, { useState, useEffect } from 'react';
import { 
  FileText, 
  Upload, 
  CheckCircle2, 
  AlertCircle, 
  Trash2, 
  ExternalLink, 
  ChevronRight,
  Sparkles,
  Info,
  Layers,
  FileCode,
  RefreshCw
} from 'lucide-react';
import { Button } from './components/Button';
import { parseTrackedChanges } from './services/docxParser';
import { analyzeChangesWithGemini } from './services/geminiService';
import { TrackedChange, DocumentData, GeminiAnalysis, EditType } from './types';

// Extend Global for Office.js
declare const Office: any;

const App: React.FC = () => {
  const [file, setFile] = useState<File | null>(null);
  const [loading, setLoading] = useState(false);
  const [analyzing, setAnalyzing] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [docData, setDocData] = useState<DocumentData | null>(null);
  const [analyses, setAnalyses] = useState<GeminiAnalysis[]>([]);
  const [isWordAddin, setIsWordAddin] = useState(false);

  useEffect(() => {
    // Check if running inside Word
    if (typeof Office !== 'undefined') {
      Office.onReady((info: any) => {
        if (info.host === Office.HostType.Word) {
          setIsWordAddin(true);
        }
      });
    }
  }, []);

  const processDocSource = async (source: File | ArrayBuffer, name: string) => {
    setLoading(true);
    setError(null);
    try {
      const changes = await parseTrackedChanges(source);
      setDocData({
        fileName: name,
        changes,
        totalInserts: changes.filter(c => c.type === EditType.INSERTION).length,
        totalDeletes: changes.filter(c => c.type === EditType.DELETION).length
      });
      // Clear file state if it's from Word sync
      if (!(source instanceof File)) setFile(null);
    } catch (err: any) {
      setError('Failed to parse document: ' + err.message);
    } finally {
      setLoading(false);
    }
  };

  const handleFileUpload = async (event: React.ChangeEvent<HTMLInputElement>) => {
    const uploadedFile = event.target.files?.[0];
    if (!uploadedFile) return;
    if (!uploadedFile.name.endsWith('.docx')) {
      setError('Please upload a valid .docx file.');
      return;
    }
    setFile(uploadedFile);
    await processDocSource(uploadedFile, uploadedFile.name);
  };

  const syncWithWord = async () => {
    if (!isWordAddin) return;
    setLoading(true);
    setError(null);

    Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 65536 }, (result: any) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        const myFile = result.value;
        const slicesCount = myFile.sliceCount;
        let slicesReceived = 0;
        let fileData: number[] = [];

        function getSlice(index: number) {
          myFile.getSliceAsync(index, (sliceResult: any) => {
            if (sliceResult.status === Office.AsyncResultStatus.Succeeded) {
              fileData = fileData.concat(sliceResult.value.data);
              slicesReceived++;
              if (slicesReceived === slicesCount) {
                myFile.closeAsync();
                const buffer = new Uint8Array(fileData).buffer;
                processDocSource(buffer, "Active Document");
              } else {
                getSlice(slicesReceived);
              }
            } else {
              myFile.closeAsync();
              setError("Failed to get document slice.");
              setLoading(false);
            }
          });
        }
        getSlice(0);
      } else {
        setError("Could not access document. Please ensure document is not protected.");
        setLoading(false);
      }
    });
  };

  const startAnalysis = async () => {
    if (!docData || docData.changes.length === 0) return;
    setAnalyzing(true);
    try {
      const results = await analyzeChangesWithGemini(docData.changes);
      setAnalyses(results);
    } catch (err: any) {
      setError('Gemini analysis failed: ' + err.message);
    } finally {
      setAnalyzing(false);
    }
  };

  const reset = () => {
    setFile(null);
    setDocData(null);
    setAnalyses([]);
    setError(null);
  };

  return (
    <div className="min-h-screen flex flex-col bg-slate-50">
      {/* Header */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-10 shadow-sm">
        <div className="max-w-7xl mx-auto px-4 h-14 flex items-center justify-between">
          <div className="flex items-center gap-2">
            <div className="bg-blue-600 p-1.5 rounded-lg">
              <FileText className="text-white w-4 h-4" />
            </div>
            <h1 className="text-md font-bold text-slate-900 tracking-tight">DocTrack Pro</h1>
            {isWordAddin && (
              <span className="bg-green-100 text-green-700 text-[10px] px-1.5 py-0.5 rounded font-bold uppercase ml-2">Word Add-in</span>
            )}
          </div>
          {(file || docData) && (
            <Button variant="outline" className="p-1.5 h-8 w-8" onClick={reset}>
              <Trash2 className="w-4 h-4" />
            </Button>
          )}
        </div>
      </header>

      <main className="flex-1 overflow-y-auto px-4 py-6">
        {!docData ? (
          <div className="space-y-6">
            <div className="text-center space-y-2">
              <h2 className="text-xl font-extrabold text-slate-900">Document Insights</h2>
              <p className="text-sm text-slate-500">Extract tracked changes and analyze edits with AI.</p>
            </div>

            {isWordAddin && (
              <Button 
                onClick={syncWithWord} 
                isLoading={loading} 
                className="w-full h-14 text-lg bg-blue-600 hover:bg-blue-700 shadow-lg shadow-blue-100"
              >
                <RefreshCw className={`w-5 h-5 ${loading ? 'animate-spin' : ''}`} />
                Sync Active Document
              </Button>
            )}

            <div className="relative">
              <div className="absolute inset-0 flex items-center"><span className="w-full border-t border-slate-200"></span></div>
              <div className="relative flex justify-center text-xs uppercase"><span className="bg-slate-50 px-2 text-slate-400">Or upload manual</span></div>
            </div>

            <div className="bg-white border-2 border-dashed border-slate-200 rounded-xl p-8 transition-all hover:border-blue-400 hover:bg-blue-50/30 group text-center">
              <input type="file" id="file-upload" className="hidden" accept=".docx" onChange={handleFileUpload} />
              <label htmlFor="file-upload" className="cursor-pointer flex flex-col items-center">
                <div className="w-12 h-12 bg-slate-100 rounded-full flex items-center justify-center mb-4 group-hover:scale-110 transition-transform">
                  <Upload className="text-slate-400 w-6 h-6 group-hover:text-blue-500" />
                </div>
                <p className="text-sm font-semibold text-slate-700">Select .docx File</p>
              </label>
            </div>
          </div>
        ) : (
          <div className="space-y-6 animate-in fade-in duration-300">
            {/* Stats */}
            <div className="grid grid-cols-2 gap-3">
              <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-sm">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Insertions</p>
                <p className="text-xl font-black text-green-600">{docData.totalInserts}</p>
              </div>
              <div className="bg-white p-4 rounded-xl border border-slate-200 shadow-sm">
                <p className="text-[10px] font-bold text-slate-400 uppercase">Deletions</p>
                <p className="text-xl font-black text-red-600">{docData.totalDeletes}</p>
              </div>
            </div>

            {/* Analysis Action */}
            <div className="bg-slate-900 rounded-xl p-4 text-white shadow-xl shadow-slate-200">
              <div className="flex items-center justify-between mb-3">
                <div className="flex items-center gap-2">
                  <Sparkles className="w-4 h-4 text-blue-400" />
                  <span className="text-sm font-bold">Gemini Review</span>
                </div>
                {analyses.length > 0 && <span className="text-[10px] text-blue-400 font-bold uppercase tracking-widest">Active</span>}
              </div>
              
              {analyses.length === 0 ? (
                <Button 
                  onClick={startAnalysis} 
                  isLoading={analyzing} 
                  variant="primary" 
                  className="w-full bg-blue-500 hover:bg-blue-600 text-xs"
                >
                  Analyze Top Changes
                </Button>
              ) : (
                <div className="text-xs text-slate-300 leading-relaxed border-t border-slate-800 pt-3">
                  <p className="italic">"{analyses[0]?.summary || 'Review complete. See breakdown below.'}"</p>
                </div>
              )}
            </div>

            {/* Change List */}
            <div className="space-y-3 pb-20">
              <h3 className="text-xs font-black text-slate-400 uppercase tracking-widest">Detailed Audit Log</h3>
              {docData.changes.map((change) => {
                const analysis = analyses.find(a => a.changeId === change.id);
                return (
                  <div key={change.id} className="bg-white border border-slate-200 rounded-xl overflow-hidden shadow-sm">
                    <div className={`h-1.5 w-full ${change.type === EditType.INSERTION ? 'bg-green-500' : 'bg-red-500'}`}></div>
                    <div className="p-4 space-y-3">
                      <div className="flex justify-between items-center">
                        <span className="text-[9px] font-bold text-slate-400 uppercase">Line {change.lineNumber}</span>
                        <span className="text-[9px] text-slate-400 italic">{change.author}</span>
                      </div>
                      <p className={`text-sm text-slate-800 font-medium ${change.type === EditType.DELETION ? 'line-through text-slate-400 opacity-60' : ''}`}>
                        {change.text}
                      </p>
                      {analysis && (
                        <div className="bg-slate-50 p-2.5 rounded-lg border border-slate-100">
                          <div className="flex items-center gap-1.5 mb-1.5">
                            <span className={`text-[8px] font-bold px-1 rounded ${
                              analysis.impact === 'high' ? 'bg-orange-100 text-orange-600' : 'bg-blue-100 text-blue-600'
                            }`}>
                              {analysis.impact.toUpperCase()}
                            </span>
                            <span className="text-[9px] font-bold text-slate-500">{analysis.category}</span>
                          </div>
                          <p className="text-[11px] text-slate-600 leading-tight">{analysis.intent}</p>
                        </div>
                      )}
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        )}

        {/* Floating Reset (Word only) */}
        {docData && isWordAddin && (
          <div className="fixed bottom-4 left-4 right-4 flex gap-2">
            <Button onClick={syncWithWord} variant="outline" className="flex-1 bg-white shadow-lg text-xs">
              <RefreshCw className={`w-3 h-3 ${loading ? 'animate-spin' : ''}`} /> Re-sync
            </Button>
          </div>
        )}

        {error && (
          <div className="fixed bottom-20 left-4 right-4 bg-red-600 text-white p-3 rounded-lg shadow-xl flex items-center gap-3 animate-in fade-in zoom-in duration-200">
            <AlertCircle className="w-5 h-5 flex-shrink-0" />
            <p className="text-xs font-medium">{error}</p>
            <button onClick={() => setError(null)} className="ml-auto opacity-70 hover:opacity-100 text-sm">✕</button>
          </div>
        )}
      </main>
    </div>
  );
};

export default App;
