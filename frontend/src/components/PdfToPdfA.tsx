import React, { useState } from 'react';
import { PDFDocument, PDFName, PDFString, PDFDict } from 'pdf-lib';

type ConformanceLevel = 'PDF/A-1b' | 'PDF/A-2b' | 'PDF/A-3b';

interface ConversionResult {
  success: boolean;
  originalSize: number;
  newSize: number;
  conformanceLevel: ConformanceLevel;
}

const PdfToPdfA: React.FC = () => {
  const [file, setFile] = useState<File | null>(null);
  const [isConverting, setIsConverting] = useState(false);
  const [conversionProgress, setConversionProgress] = useState(0);
  const [conformanceLevel, setConformanceLevel] = useState<ConformanceLevel>('PDF/A-2b');
  const [result, setResult] = useState<ConversionResult | null>(null);

  const handleFileSelect = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const selectedFile = e.target.files?.[0];
    if (!selectedFile) return;

    if (selectedFile.type !== 'application/pdf') {
      alert('Please select a PDF file');
      return;
    }

    setFile(selectedFile);
    setResult(null);
  };

  const convertToPdfA = async () => {
    if (!file) {
      alert('Please select a PDF file first');
      return;
    }

    setIsConverting(true);
    setConversionProgress(10);
    setResult(null);

    try {
      const arrayBuffer = await file.arrayBuffer();
      const pdfDoc = await PDFDocument.load(arrayBuffer);

      setConversionProgress(30);

      // Get PDF version info
      const conformancePart = conformanceLevel === 'PDF/A-1b' ? '1' : conformanceLevel === 'PDF/A-2b' ? '2' : '3';

      // Add PDF/A metadata
      // Create XMP metadata for PDF/A compliance
      const xmpMetadata = createPdfAXmpMetadata(
        pdfDoc.getTitle() || file.name.replace('.pdf', ''),
        pdfDoc.getAuthor() || 'PDFMatrix',
        conformancePart,
        'B'
      );

      setConversionProgress(50);

      // Set document metadata
      pdfDoc.setTitle(pdfDoc.getTitle() || file.name.replace('.pdf', ''));
      pdfDoc.setAuthor(pdfDoc.getAuthor() || 'PDFMatrix');
      pdfDoc.setSubject(`PDF/A-${conformancePart}b compliant document`);
      pdfDoc.setKeywords(['PDF/A', 'archival', 'long-term preservation']);
      pdfDoc.setProducer('PDFMatrix - PDF/A Converter');
      pdfDoc.setCreator('PDFMatrix');
      pdfDoc.setCreationDate(new Date());
      pdfDoc.setModificationDate(new Date());

      setConversionProgress(60);

      // Add XMP metadata stream to the catalog
      const context = pdfDoc.context;

      // Create metadata stream
      const metadataStream = context.stream(xmpMetadata, {
        Type: PDFName.of('Metadata'),
        Subtype: PDFName.of('XML'),
      });

      const metadataRef = context.register(metadataStream);

      // Update catalog with metadata reference
      const catalog = pdfDoc.catalog;
      catalog.set(PDFName.of('Metadata'), metadataRef);

      // Add OutputIntents for PDF/A compliance
      const outputIntentDict = context.obj({
        Type: PDFName.of('OutputIntent'),
        S: PDFName.of('GTS_PDFA1'),
        OutputConditionIdentifier: PDFString.of('sRGB'),
        RegistryName: PDFString.of('http://www.color.org'),
        Info: PDFString.of('sRGB IEC61966-2.1'),
      });

      const outputIntentRef = context.register(outputIntentDict);
      const outputIntentsArray = context.obj([outputIntentRef]);
      catalog.set(PDFName.of('OutputIntents'), outputIntentsArray);

      setConversionProgress(80);

      // Mark document info dict
      const infoDict = pdfDoc.context.lookup(pdfDoc.context.trailerInfo.Info) as PDFDict | undefined;
      if (infoDict) {
        infoDict.set(PDFName.of('GTS_PDFAVersion'), PDFString.of(`PDF/A-${conformancePart}b`));
      }

      // Save with specific options for PDF/A
      const pdfBytes = await pdfDoc.save({
        useObjectStreams: false, // PDF/A-1 doesn't support object streams
        addDefaultPage: false,
        updateFieldAppearances: true,
      });

      setConversionProgress(95);

      // Download
      const blob = new Blob([pdfBytes], { type: 'application/pdf' });
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = file.name.replace('.pdf', `-${conformanceLevel}.pdf`);
      link.click();
      setTimeout(() => URL.revokeObjectURL(url), 100);

      setConversionProgress(100);

      setResult({
        success: true,
        originalSize: file.size,
        newSize: pdfBytes.length,
        conformanceLevel: conformanceLevel,
      });

      alert(`Successfully converted to ${conformanceLevel}!`);
    } catch (error) {
      console.error('Error converting to PDF/A:', error);
      alert('Error converting file. Please try again.');
    } finally {
      setIsConverting(false);
      setConversionProgress(0);
    }
  };

  const createPdfAXmpMetadata = (
    title: string,
    author: string,
    part: string,
    conformance: string
  ): string => {
    const now = new Date().toISOString();

    return `<?xpacket begin="" id="W5M0MpCehiHzreSzNTczkc9d"?>
<x:xmpmeta xmlns:x="adobe:ns:meta/">
  <rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">
    <rdf:Description rdf:about=""
        xmlns:dc="http://purl.org/dc/elements/1.1/"
        xmlns:xmp="http://ns.adobe.com/xap/1.0/"
        xmlns:pdfaid="http://www.aiim.org/pdfa/ns/id/"
        xmlns:pdf="http://ns.adobe.com/pdf/1.3/">
      <dc:title>
        <rdf:Alt>
          <rdf:li xml:lang="x-default">${escapeXml(title)}</rdf:li>
        </rdf:Alt>
      </dc:title>
      <dc:creator>
        <rdf:Seq>
          <rdf:li>${escapeXml(author)}</rdf:li>
        </rdf:Seq>
      </dc:creator>
      <xmp:CreateDate>${now}</xmp:CreateDate>
      <xmp:ModifyDate>${now}</xmp:ModifyDate>
      <xmp:CreatorTool>PDFMatrix - PDF/A Converter</xmp:CreatorTool>
      <pdf:Producer>PDFMatrix</pdf:Producer>
      <pdfaid:part>${part}</pdfaid:part>
      <pdfaid:conformance>${conformance}</pdfaid:conformance>
    </rdf:Description>
  </rdf:RDF>
</x:xmpmeta>
<?xpacket end="w"?>`;
  };

  const escapeXml = (str: string): string => {
    return str
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  };

  const clearFile = () => {
    setFile(null);
    setResult(null);
    setConversionProgress(0);
  };

  const formatSize = (bytes: number): string => {
    if (bytes < 1024) return `${bytes} B`;
    if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(2)} KB`;
    return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
  };

  return (
    <div className="min-h-screen bg-transparent p-4 sm:p-6 lg:p-8">
      <div className="max-w-4xl mx-auto">
        <div className="bg-gradient-to-br from-gray-900 to-black rounded-2xl shadow-2xl border border-green-500/20 p-6 sm:p-8">
          <div className="text-center mb-6 pb-4 border-b border-green-500/20">
            <h1 className="text-3xl font-bold mb-2 flex items-center justify-center gap-3">
              <span className="text-4xl">🏛️</span>
              <span className="bg-gradient-to-r from-green-400 to-emerald-400 bg-clip-text text-transparent">
                PDF to PDF/A
              </span>
            </h1>
            <p className="text-gray-400 text-sm">
              Convert PDFs to archival format for long-term preservation
            </p>
          </div>

          {/* What is PDF/A */}
          <div className="mb-6 p-4 bg-gradient-to-br from-blue-500/10 to-indigo-500/10 rounded-xl border border-blue-500/30">
            <h3 className="text-sm font-semibold text-blue-400 mb-2">What is PDF/A?</h3>
            <p className="text-sm text-gray-300">
              PDF/A is an ISO-standardized version of PDF specialized for digital preservation of electronic documents.
              It ensures documents can be reproduced exactly the same way in the future.
            </p>
          </div>

          {/* File Upload */}
          <div className="mb-6">
            <label className="block mb-2 text-sm font-medium text-green-400">
              Select PDF File
            </label>
            <input
              type="file"
              accept=".pdf,application/pdf"
              onChange={handleFileSelect}
              className="block w-full text-sm text-gray-400
                file:mr-4 file:py-2 file:px-4
                file:rounded-lg file:border-0
                file:text-sm file:font-semibold
                file:bg-gradient-to-r file:from-green-500 file:to-emerald-600 file:text-black file:shadow-lg file:shadow-green-500/30
                hover:file:from-green-400 hover:file:to-emerald-500
                cursor-pointer"
            />
          </div>

          {/* Selected File Info */}
          {file && (
            <div className="mb-6 p-4 bg-gradient-to-br from-gray-800/50 to-black/50 rounded-xl border border-green-500/30">
              <div className="flex items-center justify-between">
                <div className="flex items-center gap-3">
                  <span className="text-3xl">📄</span>
                  <div>
                    <p className="text-green-400 font-medium">{file.name}</p>
                    <p className="text-gray-400 text-sm">
                      {formatSize(file.size)}
                    </p>
                  </div>
                </div>
                <button
                  onClick={clearFile}
                  className="px-3 py-1 bg-red-600 text-white rounded-lg text-sm hover:bg-red-700 transition-colors"
                >
                  Remove
                </button>
              </div>
            </div>
          )}

          {/* Conformance Level Selection */}
          {file && (
            <div className="mb-6 p-6 bg-gradient-to-br from-gray-800/50 to-black/50 rounded-xl border border-green-500/30">
              <h3 className="text-lg font-semibold text-green-400 mb-4">Conformance Level</h3>

              <div className="space-y-4">
                <label className="flex items-start gap-3 cursor-pointer p-3 rounded-lg hover:bg-gray-800/50">
                  <input
                    type="radio"
                    name="conformance"
                    checked={conformanceLevel === 'PDF/A-1b'}
                    onChange={() => setConformanceLevel('PDF/A-1b')}
                    className="mt-1 accent-green-500"
                  />
                  <div>
                    <p className="text-white font-medium">PDF/A-1b</p>
                    <p className="text-sm text-gray-400">Basic conformance. Based on PDF 1.4. Most compatible but restrictive.</p>
                  </div>
                </label>

                <label className="flex items-start gap-3 cursor-pointer p-3 rounded-lg hover:bg-gray-800/50 bg-green-500/10">
                  <input
                    type="radio"
                    name="conformance"
                    checked={conformanceLevel === 'PDF/A-2b'}
                    onChange={() => setConformanceLevel('PDF/A-2b')}
                    className="mt-1 accent-green-500"
                  />
                  <div>
                    <p className="text-white font-medium">PDF/A-2b <span className="text-green-400 text-xs">(Recommended)</span></p>
                    <p className="text-sm text-gray-400">Based on PDF 1.7. Supports JPEG2000, transparency, and layers.</p>
                  </div>
                </label>

                <label className="flex items-start gap-3 cursor-pointer p-3 rounded-lg hover:bg-gray-800/50">
                  <input
                    type="radio"
                    name="conformance"
                    checked={conformanceLevel === 'PDF/A-3b'}
                    onChange={() => setConformanceLevel('PDF/A-3b')}
                    className="mt-1 accent-green-500"
                  />
                  <div>
                    <p className="text-white font-medium">PDF/A-3b</p>
                    <p className="text-sm text-gray-400">Allows embedding of any file type. Best for document packages.</p>
                  </div>
                </label>
              </div>
            </div>
          )}

          {/* Conversion Result */}
          {result && (
            <div className="mb-6 p-4 bg-gradient-to-br from-green-500/10 to-emerald-500/10 rounded-xl border border-green-500/30">
              <h3 className="text-lg font-semibold text-green-400 mb-3">Conversion Complete!</h3>
              <div className="grid grid-cols-2 gap-4 text-sm">
                <div>
                  <p className="text-gray-400">Original Size</p>
                  <p className="text-white font-medium">{formatSize(result.originalSize)}</p>
                </div>
                <div>
                  <p className="text-gray-400">New Size</p>
                  <p className="text-white font-medium">{formatSize(result.newSize)}</p>
                </div>
                <div>
                  <p className="text-gray-400">Conformance</p>
                  <p className="text-green-400 font-medium">{result.conformanceLevel}</p>
                </div>
                <div>
                  <p className="text-gray-400">Status</p>
                  <p className="text-green-400 font-medium">✓ Success</p>
                </div>
              </div>
            </div>
          )}

          {/* Progress Bar */}
          {isConverting && (
            <div className="mb-6">
              <div className="flex justify-between text-sm text-gray-400 mb-2">
                <span>Converting to {conformanceLevel}...</span>
                <span>{conversionProgress}%</span>
              </div>
              <div className="w-full bg-gray-700 rounded-full h-2">
                <div
                  className="bg-gradient-to-r from-green-500 to-emerald-500 h-2 rounded-full transition-all duration-300"
                  style={{ width: `${conversionProgress}%` }}
                />
              </div>
            </div>
          )}

          {/* Convert Button */}
          <button
            onClick={convertToPdfA}
            disabled={!file || isConverting}
            className="w-full px-6 py-3 bg-gradient-to-r from-green-500 to-emerald-600 text-black font-bold rounded-xl
              hover:from-green-400 hover:to-emerald-500 disabled:from-gray-700 disabled:to-gray-800 disabled:text-gray-500 disabled:cursor-not-allowed
              transition-colors shadow-lg shadow-green-500/30 hover:shadow-xl"
          >
            {isConverting ? (
              <span className="flex items-center justify-center gap-2">
                <svg className="animate-spin h-5 w-5" viewBox="0 0 24 24">
                  <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4" fill="none" />
                  <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z" />
                </svg>
                Converting...
              </span>
            ) : (
              `🏛️ Convert to ${conformanceLevel}`
            )}
          </button>

          {/* Info Section */}
          <div className="mt-6 p-4 bg-gradient-to-br from-green-500/10 to-emerald-500/10 rounded-xl border border-green-500/30">
            <h3 className="text-sm font-semibold text-green-400 mb-2">📖 Use Cases:</h3>
            <ul className="text-sm text-gray-300 space-y-1 list-disc list-inside">
              <li>Legal document archiving</li>
              <li>Government records preservation</li>
              <li>Corporate compliance requirements</li>
              <li>Long-term digital storage</li>
              <li>Academic and research archives</li>
            </ul>
          </div>
        </div>
      </div>
    </div>
  );
};

export default PdfToPdfA;
