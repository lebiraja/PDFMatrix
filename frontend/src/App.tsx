import { useState } from 'react';
import './App.css';
import PdfMerger from './components/PdfMerger';
import PdfSplitter from './components/PdfSplitter';
import PdfCompressor from './components/PdfCompressor';
import PdfRotation from './components/PdfRotation';
import PdfToImages from './components/PdfToImages';
import ImagesToPdf from './components/ImagesToPdf';
import PdfPageNumbers from './components/PdfPageNumbers';
import PdfWatermark from './components/PdfWatermark';
import PdfResize from './components/PdfResize';
import PdfReorder from './components/PdfReorder';
// New conversion components
import WordToPdf from './components/WordToPdf';
import ExcelToPdf from './components/ExcelToPdf';
import PowerPointToPdf from './components/PowerPointToPdf';
import HtmlToPdf from './components/HtmlToPdf';
import PdfToWord from './components/PdfToWord';
import PdfToExcel from './components/PdfToExcel';
import PdfToPowerPoint from './components/PdfToPowerPoint';
import PdfToPdfA from './components/PdfToPdfA';

type TabType = 'merger' | 'splitter' | 'compressor' | 'rotation' | 'pdfToImages' | 'imagesToPdf' | 'pageNumbers' | 'watermark' | 'resize' | 'reorder' | 'wordToPdf' | 'excelToPdf' | 'pptToPdf' | 'htmlToPdf' | 'pdfToWord' | 'pdfToExcel' | 'pdfToPpt' | 'pdfToPdfA';

interface MenuItem {
  id: TabType;
  label: string;
  icon: string;
  description: string;
  category?: string;
}

function App() {
  const [activeTab, setActiveTab] = useState<TabType>('merger');
  const [sidebarOpen, setSidebarOpen] = useState(false);

  const menuItems: MenuItem[] = [
    // Organize PDF
    { id: 'merger', label: 'Merge PDF', icon: '📄', description: 'Combine multiple PDFs', category: 'Organize' },
    { id: 'splitter', label: 'Split PDF', icon: '✂️', description: 'Split PDF into parts', category: 'Organize' },
    { id: 'compressor', label: 'Compress PDF', icon: '🗜️', description: 'Reduce file size', category: 'Organize' },
    { id: 'rotation', label: 'Rotate Pages', icon: '🔄', description: 'Rotate PDF pages', category: 'Organize' },
    { id: 'reorder', label: 'Reorder Pages', icon: '🔀', description: 'Rearrange pages', category: 'Organize' },
    { id: 'resize', label: 'Resize Pages', icon: '📐', description: 'Change page size', category: 'Organize' },
    // Convert TO PDF
    { id: 'imagesToPdf', label: 'Images to PDF', icon: '📸', description: 'Create PDF from images', category: 'Convert to PDF' },
    { id: 'wordToPdf', label: 'Word to PDF', icon: '📝', description: 'DOCX to PDF', category: 'Convert to PDF' },
    { id: 'excelToPdf', label: 'Excel to PDF', icon: '📊', description: 'XLSX to PDF', category: 'Convert to PDF' },
    { id: 'pptToPdf', label: 'PowerPoint to PDF', icon: '📽️', description: 'PPTX to PDF', category: 'Convert to PDF' },
    { id: 'htmlToPdf', label: 'HTML to PDF', icon: '🌐', description: 'Web page to PDF', category: 'Convert to PDF' },
    // Convert FROM PDF
    { id: 'pdfToImages', label: 'PDF to Images', icon: '🖼️', description: 'Convert to images', category: 'Convert from PDF' },
    { id: 'pdfToWord', label: 'PDF to Word', icon: '📄', description: 'PDF to DOCX', category: 'Convert from PDF' },
    { id: 'pdfToExcel', label: 'PDF to Excel', icon: '📊', description: 'PDF to XLSX', category: 'Convert from PDF' },
    { id: 'pdfToPpt', label: 'PDF to PowerPoint', icon: '📽️', description: 'PDF to PPTX', category: 'Convert from PDF' },
    { id: 'pdfToPdfA', label: 'PDF to PDF/A', icon: '🏛️', description: 'Archival format', category: 'Convert from PDF' },
    // Edit PDF
    { id: 'pageNumbers', label: 'Page Numbers', icon: '🔢', description: 'Add page numbers', category: 'Edit' },
    { id: 'watermark', label: 'Watermark', icon: '💧', description: 'Add watermarks', category: 'Edit' },
  ];

  const currentTool = menuItems.find(item => item.id === activeTab);

  return (
    <div className="flex h-screen bg-black overflow-hidden">
      {/* Sidebar */}
      <aside className={`
        fixed lg:static inset-y-0 left-0 z-50
        w-72 bg-gradient-to-b from-gray-900 to-black
        border-r border-green-500/20
        transform transition-transform duration-300 ease-in-out
        ${sidebarOpen ? 'translate-x-0' : '-translate-x-full lg:translate-x-0'}
        flex flex-col
      `}>
        {/* Logo Section */}
        <div className="p-6 border-b border-green-500/20">
          <div className="flex items-center gap-3">
            <div className="w-12 h-12  rounded-xl flex items-center justify-center shadow-lg shadow-green-500/50 p-2">
              <img 
                src="/favicon.svg" 
                alt="PDFMatrix Logo" 
                className="w-full h-full object-contain"
              />
            </div>
            <div>
              <h1 className="text-2xl font-bold bg-gradient-to-r from-green-400 to-emerald-400 bg-clip-text text-transparent">
                PDFMatrix
              </h1>
              <p className="text-xs text-gray-400">Professional PDF Tools</p>
            </div>
          </div>
        </div>

        {/* Navigation Menu */}
        <nav className="flex-1 overflow-y-auto py-4 px-3 scrollbar-thin scrollbar-thumb-green-500/20 scrollbar-track-transparent">
          {/* Group menu items by category */}
          {['Organize', 'Convert to PDF', 'Convert from PDF', 'Edit'].map((category) => (
            <div key={category} className="mb-4">
              <h3 className="px-4 py-2 text-xs font-semibold text-gray-500 uppercase tracking-wider">
                {category}
              </h3>
              <div className="space-y-1">
                {menuItems.filter(item => item.category === category).map((item) => (
                  <button
                    key={item.id}
                    onClick={() => {
                      setActiveTab(item.id);
                      setSidebarOpen(false);
                    }}
                    className={`
                      w-full text-left px-4 py-2.5 rounded-xl
                      transition-all duration-200
                      group relative overflow-hidden
                      ${activeTab === item.id
                        ? 'bg-gradient-to-r from-green-500/20 to-emerald-500/20 border border-green-500/50 shadow-lg shadow-green-500/20'
                        : 'hover:bg-gray-800/50 border border-transparent'
                      }
                    `}
                  >
                    <div className="flex items-center gap-3 relative z-10">
                      <span className={`
                        text-xl transition-transform duration-200
                        ${activeTab === item.id ? 'scale-110' : 'group-hover:scale-110'}
                      `}>
                        {item.icon}
                      </span>
                      <div className="flex-1 min-w-0">
                        <p className={`
                          font-semibold text-sm truncate
                          ${activeTab === item.id ? 'text-green-400' : 'text-gray-300 group-hover:text-green-400'}
                        `}>
                          {item.label}
                        </p>
                      </div>
                    </div>
                    {activeTab === item.id && (
                      <div className="absolute inset-0 bg-gradient-to-r from-green-500/10 to-transparent animate-pulse" />
                    )}
                  </button>
                ))}
              </div>
            </div>
          ))}
        </nav>

        {/* Footer */}
        <div className="p-4 border-t border-green-500/20">
          <div className="bg-gray-900/50 rounded-xl p-3 border border-green-500/10">
            <p className="text-xs text-gray-400 text-center">
              🚀 <span className="text-green-400 font-semibold">100%</span> Client-Side Processing
            </p>
            <p className="text-xs text-gray-500 text-center mt-1">
              Your files never leave your device
            </p>
          </div>
        </div>
      </aside>

      {/* Mobile Overlay */}
      {sidebarOpen && (
        <div
          className="fixed inset-0 bg-black/60 backdrop-blur-sm z-40 lg:hidden"
          onClick={() => setSidebarOpen(false)}
        />
      )}

      {/* Main Content */}
      <main className="flex-1 flex flex-col overflow-hidden">
        {/* Top Bar */}
        <header className="bg-gradient-to-r from-gray-900 to-black border-b border-green-500/20 px-4 lg:px-8 py-4">
          <div className="flex items-center justify-between">
            <div className="flex items-center gap-4">
              {/* Mobile Menu Button */}
              <button
                onClick={() => setSidebarOpen(!sidebarOpen)}
                className="lg:hidden p-2 rounded-lg bg-gray-800 border border-green-500/20 text-green-400 hover:bg-gray-700 transition-colors"
              >
                <svg className="w-6 h-6" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                  <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M4 6h16M4 12h16M4 18h16" />
                </svg>
              </button>

              {/* Current Tool Info */}
              <div className="flex items-center gap-3">
                <div className="hidden sm:flex w-10 h-10 bg-gradient-to-br from-green-400 to-emerald-600 rounded-lg items-center justify-center shadow-lg shadow-green-500/30">
                  <span className="text-2xl">{currentTool?.icon}</span>
                </div>
                <div>
                  <h2 className="text-lg lg:text-xl font-bold text-green-400">
                    {currentTool?.label}
                  </h2>
                  <p className="text-xs text-gray-400 hidden sm:block">
                    {currentTool?.description}
                  </p>
                </div>
              </div>
            </div>
          </div>
        </header>

        {/* Content Area */}
        <div className="flex-1 overflow-y-auto bg-gradient-to-br from-gray-950 via-black to-gray-900">
          <div className="min-h-full">
            {/* Organize PDF */}
            {activeTab === 'merger' && <PdfMerger />}
            {activeTab === 'splitter' && <PdfSplitter />}
            {activeTab === 'compressor' && <PdfCompressor />}
            {activeTab === 'rotation' && <PdfRotation />}
            {activeTab === 'reorder' && <PdfReorder />}
            {activeTab === 'resize' && <PdfResize />}
            {/* Convert TO PDF */}
            {activeTab === 'imagesToPdf' && <ImagesToPdf />}
            {activeTab === 'wordToPdf' && <WordToPdf />}
            {activeTab === 'excelToPdf' && <ExcelToPdf />}
            {activeTab === 'pptToPdf' && <PowerPointToPdf />}
            {activeTab === 'htmlToPdf' && <HtmlToPdf />}
            {/* Convert FROM PDF */}
            {activeTab === 'pdfToImages' && <PdfToImages />}
            {activeTab === 'pdfToWord' && <PdfToWord />}
            {activeTab === 'pdfToExcel' && <PdfToExcel />}
            {activeTab === 'pdfToPpt' && <PdfToPowerPoint />}
            {activeTab === 'pdfToPdfA' && <PdfToPdfA />}
            {/* Edit PDF */}
            {activeTab === 'pageNumbers' && <PdfPageNumbers />}
            {activeTab === 'watermark' && <PdfWatermark />}
          </div>
        </div>
      </main>
    </div>
  );
}

export default App;
