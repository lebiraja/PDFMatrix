import React, { useState } from 'react';
import JSZip from 'jszip';
import { jsPDF } from 'jspdf';

interface SlideData {
  index: number;
  imageUrl: string;
  title?: string;
}

const PowerPointToPdf: React.FC = () => {
  const [file, setFile] = useState<File | null>(null);
  const [slides, setSlides] = useState<SlideData[]>([]);
  const [isConverting, setIsConverting] = useState(false);
  const [isLoading, setIsLoading] = useState(false);
  const [conversionProgress, setConversionProgress] = useState(0);

  const handleFileSelect = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const selectedFile = e.target.files?.[0];
    if (!selectedFile) return;

    if (!selectedFile.name.match(/\.(pptx|ppt)$/i)) {
      alert('Please select a valid PowerPoint file (.pptx)');
      return;
    }

    setFile(selectedFile);
    setIsLoading(true);
    setSlides([]);

    try {
      const arrayBuffer = await selectedFile.arrayBuffer();
      const zip = await JSZip.loadAsync(arrayBuffer);

      // Extract slide images from PPTX
      const slideImages: SlideData[] = [];
      const mediaFiles = Object.keys(zip.files).filter(
        name => name.startsWith('ppt/media/') && name.match(/\.(png|jpg|jpeg|gif|emf|wmf)$/i)
      );

      // Try to get slide thumbnails or media
      const thumbnailFolder = zip.folder('docProps');
      const thumbnail = thumbnailFolder?.file('thumbnail.jpeg');

      if (thumbnail) {
        const blob = await thumbnail.async('blob');
        const url = URL.createObjectURL(blob);
        slideImages.push({ index: 0, imageUrl: url, title: 'Thumbnail' });
      }

      // Extract slide XML to count slides
      const slideFiles = Object.keys(zip.files).filter(
        name => name.match(/ppt\/slides\/slide\d+\.xml$/)
      );

      // Create placeholder slides with media
      for (let i = 0; i < slideFiles.length; i++) {
        // Check if there's a corresponding media file
        const mediaFile = mediaFiles[i];
        if (mediaFile) {
          const blob = await zip.files[mediaFile].async('blob');
          const url = URL.createObjectURL(blob);
          slideImages.push({ index: i + 1, imageUrl: url, title: `Slide ${i + 1}` });
        }
      }

      if (slideImages.length === 0) {
        // If no images found, create info slides
        for (let i = 0; i < slideFiles.length; i++) {
          slideImages.push({
            index: i + 1,
            imageUrl: '',
            title: `Slide ${i + 1}`
          });
        }
      }

      setSlides(slideImages);
    } catch (error) {
      console.error('Error reading PowerPoint file:', error);
      alert('Error reading file. Please ensure it is a valid .pptx file.');
    } finally {
      setIsLoading(false);
    }
  };

  const convertToPdf = async () => {
    if (!file) {
      alert('Please select a PowerPoint file first');
      return;
    }

    setIsConverting(true);
    setConversionProgress(10);

    try {
      const arrayBuffer = await file.arrayBuffer();
      const zip = await JSZip.loadAsync(arrayBuffer);

      // Get all slide files
      const slideFiles = Object.keys(zip.files)
        .filter(name => name.match(/ppt\/slides\/slide\d+\.xml$/))
        .sort((a, b) => {
          const numA = parseInt(a.match(/slide(\d+)/)?.[1] || '0');
          const numB = parseInt(b.match(/slide(\d+)/)?.[1] || '0');
          return numA - numB;
        });

      setConversionProgress(30);

      // Create PDF in landscape (typical slide orientation)
      const pdf = new jsPDF({
        orientation: 'landscape',
        unit: 'mm',
        format: 'a4',
      });

      const pageWidth = pdf.internal.pageSize.getWidth();
      const pageHeight = pdf.internal.pageSize.getHeight();

      // Get media files
      const mediaFiles = Object.keys(zip.files).filter(
        name => name.startsWith('ppt/media/') && name.match(/\.(png|jpg|jpeg)$/i)
      );

      for (let i = 0; i < slideFiles.length; i++) {
        if (i > 0) {
          pdf.addPage();
        }

        setConversionProgress(30 + Math.floor((i / slideFiles.length) * 50));

        // Add slide number and background
        pdf.setFillColor(240, 240, 240);
        pdf.rect(0, 0, pageWidth, pageHeight, 'F');

        // Try to add image if available
        const mediaFile = mediaFiles[i];
        if (mediaFile) {
          try {
            const blob = await zip.files[mediaFile].async('blob');
            const base64 = await blobToBase64(blob);
            const format = mediaFile.match(/\.(png|jpg|jpeg)$/i)?.[1]?.toUpperCase() || 'JPEG';

            // Add image centered on page
            const imgWidth = pageWidth - 20;
            const imgHeight = pageHeight - 30;
            pdf.addImage(base64, format as 'JPEG' | 'PNG', 10, 10, imgWidth, imgHeight);
          } catch (imgError) {
            console.error('Error adding image:', imgError);
          }
        }

        // Add slide number
        pdf.setFontSize(12);
        pdf.setTextColor(100, 100, 100);
        pdf.text(`Slide ${i + 1} of ${slideFiles.length}`, pageWidth / 2, pageHeight - 5, { align: 'center' });

        // Extract and add text content from slide XML
        try {
          const slideXml = await zip.files[slideFiles[i]].async('string');
          const textContent = extractTextFromSlideXml(slideXml);

          if (textContent && !mediaFile) {
            pdf.setFontSize(14);
            pdf.setTextColor(0, 0, 0);

            const lines = pdf.splitTextToSize(textContent, pageWidth - 40);
            pdf.text(lines, 20, 30);
          }
        } catch (xmlError) {
          console.error('Error extracting slide text:', xmlError);
        }
      }

      setConversionProgress(90);

      // Download PDF
      const fileName = file.name.replace(/\.(pptx?|ppt)$/i, '') + '.pdf';
      pdf.save(fileName);

      setConversionProgress(100);
      alert('Successfully converted to PDF!');
    } catch (error) {
      console.error('Error converting to PDF:', error);
      alert('Error converting file. Please try again.');
    } finally {
      setIsConverting(false);
      setConversionProgress(0);
    }
  };

  const blobToBase64 = (blob: Blob): Promise<string> => {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onloadend = () => resolve(reader.result as string);
      reader.onerror = reject;
      reader.readAsDataURL(blob);
    });
  };

  const extractTextFromSlideXml = (xml: string): string => {
    // Extract text from <a:t> tags in slide XML
    const textMatches = xml.match(/<a:t>([^<]*)<\/a:t>/g) || [];
    const texts = textMatches.map(match => match.replace(/<\/?a:t>/g, ''));
    return texts.join(' ').trim();
  };

  const clearFile = () => {
    // Clean up blob URLs
    slides.forEach(slide => {
      if (slide.imageUrl) {
        URL.revokeObjectURL(slide.imageUrl);
      }
    });
    setFile(null);
    setSlides([]);
    setConversionProgress(0);
  };

  return (
    <div className="min-h-screen bg-transparent p-4 sm:p-6 lg:p-8">
      <div className="max-w-4xl mx-auto">
        <div className="bg-gradient-to-br from-gray-900 to-black rounded-2xl shadow-2xl border border-green-500/20 p-6 sm:p-8">
          <div className="text-center mb-6 pb-4 border-b border-green-500/20">
            <h1 className="text-3xl font-bold mb-2 flex items-center justify-center gap-3">
              <span className="text-4xl">📽️</span>
              <span className="bg-gradient-to-r from-green-400 to-emerald-400 bg-clip-text text-transparent">
                PowerPoint to PDF
              </span>
            </h1>
            <p className="text-gray-400 text-sm">
              Convert PowerPoint presentations (.pptx) to PDF
            </p>
          </div>

          {/* File Upload */}
          <div className="mb-6">
            <label className="block mb-2 text-sm font-medium text-green-400">
              Select PowerPoint File
            </label>
            <input
              type="file"
              accept=".pptx,.ppt,application/vnd.openxmlformats-officedocument.presentationml.presentation,application/vnd.ms-powerpoint"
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
                  <span className="text-3xl">📽️</span>
                  <div>
                    <p className="text-green-400 font-medium">{file.name}</p>
                    <p className="text-gray-400 text-sm">
                      {(file.size / 1024).toFixed(2)} KB
                      {slides.length > 0 && ` • ${slides.length} slide(s) detected`}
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

          {/* Loading */}
          {isLoading && (
            <div className="mb-6 text-center text-gray-400">
              <svg className="animate-spin h-8 w-8 mx-auto mb-2 text-green-500" viewBox="0 0 24 24">
                <circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4" fill="none" />
                <path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z" />
              </svg>
              Analyzing presentation...
            </div>
          )}

          {/* Slide Preview */}
          {slides.length > 0 && (
            <div className="mb-6">
              <h3 className="text-lg font-semibold text-green-400 mb-3">
                Slides Preview ({slides.length})
              </h3>
              <div className="grid grid-cols-2 md:grid-cols-3 lg:grid-cols-4 gap-4">
                {slides.map((slide, index) => (
                  <div
                    key={index}
                    className="bg-gray-800/50 rounded-lg overflow-hidden border border-green-500/30"
                  >
                    {slide.imageUrl ? (
                      <img
                        src={slide.imageUrl}
                        alt={slide.title}
                        className="w-full h-24 object-cover"
                      />
                    ) : (
                      <div className="w-full h-24 flex items-center justify-center bg-gray-700/50 text-gray-400">
                        <span className="text-2xl">📄</span>
                      </div>
                    )}
                    <div className="p-2 text-center">
                      <span className="text-xs text-gray-400">{slide.title}</span>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}

          {/* Progress Bar */}
          {isConverting && (
            <div className="mb-6">
              <div className="flex justify-between text-sm text-gray-400 mb-2">
                <span>Converting slides...</span>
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
            onClick={convertToPdf}
            disabled={!file || isConverting || isLoading}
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
                Converting to PDF...
              </span>
            ) : (
              '📄 Convert to PDF'
            )}
          </button>

          {/* Info Section */}
          <div className="mt-6 p-4 bg-gradient-to-br from-green-500/10 to-emerald-500/10 rounded-xl border border-green-500/30">
            <h3 className="text-sm font-semibold text-green-400 mb-2">📖 How to use:</h3>
            <ol className="text-sm text-gray-300 space-y-1 list-decimal list-inside">
              <li>Select a PowerPoint file (.pptx)</li>
              <li>Preview the detected slides</li>
              <li>Click "Convert to PDF" to download</li>
            </ol>
            <div className="mt-3 p-3 bg-yellow-500/10 rounded-lg border border-yellow-500/30">
              <p className="text-sm text-yellow-400">
                <strong>Note:</strong> Client-side conversion extracts text and images. Complex animations, transitions, and embedded objects may not be fully preserved.
              </p>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};

export default PowerPointToPdf;
