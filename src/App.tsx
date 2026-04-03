import React, { useState, useEffect, useRef } from 'react';
import { GoogleGenAI, Type } from "@google/genai";
import pptxgen from "pptxgenjs";
import { FileText, Download, Layout, Loader2, AlertCircle, CheckCircle2, Copy, Trash2, Settings, Type as TypeIcon, Palette, Maximize, Move, Image as ImageIcon, X, RotateCcw } from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { Rnd } from 'react-rnd';

// --- Constants & Types ---

type TemplateType = 'Dark Exam Mode' | 'Light Clean Mode' | 'Modern Gradient Mode' | 'Custom';

interface MCQ {
  Question: string;
  OptionA: string;
  OptionB: string;
  OptionC: string;
  OptionD: string;
}

interface BoxConfig {
  x: number; // in cm
  y: number; // in cm
  w: number; // in cm
  h: number; // in cm
}

interface StyleConfig {
  fontFamily: string;
  fontSize: number;
  fontColor: string;
  bgColor: string;
  isGradient: boolean;
  gradientColor?: string;
  backgroundImage?: string; // base64
  isRTL: boolean;
}

const DEFAULT_LAYOUTS: Record<TemplateType, { question: BoxConfig; options: BoxConfig; styles: StyleConfig }> = {
  'Dark Exam Mode': {
    question: { x: 5.29, y: 14.97, w: 49.27, h: 6.47 },
    options: { x: 5.29, y: 24.46, w: 66.14, h: 12.57 },
    styles: {
      fontFamily: 'Times New Roman',
      fontSize: 72,
      fontColor: '#FFFFFF',
      bgColor: '#000000',
      isGradient: false,
      isRTL: false
    }
  },
  'Light Clean Mode': {
    question: { x: 8.13, y: 9.14, w: 65.02, h: 9.14 },
    options: { x: 8.13, y: 20.57, w: 65.02, h: 18.29 },
    styles: {
      fontFamily: 'Calibri',
      fontSize: 40,
      fontColor: '#000000',
      bgColor: '#FFFFFF',
      isGradient: false,
      isRTL: false
    }
  },
  'Modern Gradient Mode': {
    question: { x: 4.06, y: 6.86, w: 73.15, h: 11.43 },
    options: { x: 4.06, y: 22.86, w: 73.15, h: 18.29 },
    styles: {
      fontFamily: 'Arial',
      fontSize: 50,
      fontColor: '#FFFFFF',
      bgColor: '#4B0082',
      isGradient: true,
      gradientColor: '#8A2BE2',
      isRTL: false
    }
  },
  'Custom': {
    question: { x: 5, y: 5, w: 40, h: 10 },
    options: { x: 5, y: 20, w: 60, h: 20 },
    styles: {
      fontFamily: 'Arial',
      fontSize: 40,
      fontColor: '#000000',
      bgColor: '#F0F0F0',
      isGradient: false,
      isRTL: false
    }
  }
};

const SLIDE_WIDTH_CM = 81.28;
const SLIDE_HEIGHT_CM = 45.72;

const TEMPLATES: TemplateType[] = ['Dark Exam Mode', 'Light Clean Mode', 'Modern Gradient Mode', 'Custom'];

// --- Helper Functions ---

const cmToInches = (cm: number) => cm / 2.54;

export default function App() {
  const [inputText, setInputText] = useState('');
  const [selectedTemplate, setSelectedTemplate] = useState<TemplateType>('Dark Exam Mode');
  const [isGenerating, setIsGenerating] = useState(false);
  const [generationStatus, setGenerationStatus] = useState('');
  const [error, setError] = useState<string | null>(null);
  const [success, setSuccess] = useState<boolean>(false);

  // Layout & Style State
  const [layout, setLayout] = useState<{ question: BoxConfig; options: BoxConfig }>(DEFAULT_LAYOUTS['Dark Exam Mode']);
  const [styles, setStyles] = useState<StyleConfig>(DEFAULT_LAYOUTS['Dark Exam Mode'].styles);

  // Preview Scaling
  const previewRef = useRef<HTMLDivElement>(null);
  const [previewWidth, setPreviewWidth] = useState(0);

  useEffect(() => {
    const updateWidth = () => {
      if (previewRef.current) {
        setPreviewWidth(previewRef.current.offsetWidth);
      }
    };
    updateWidth();
    window.addEventListener('resize', updateWidth);
    return () => window.removeEventListener('resize', updateWidth);
  }, []);

  const scale = previewWidth / SLIDE_WIDTH_CM;

  const handleTemplateChange = (template: TemplateType) => {
    setSelectedTemplate(template);
    setLayout({
      question: DEFAULT_LAYOUTS[template].question,
      options: DEFAULT_LAYOUTS[template].options
    });
    setStyles(DEFAULT_LAYOUTS[template].styles);
  };

  const handleGenerate = async () => {
    if (!inputText.trim()) {
      setError("Please paste some MCQs first.");
      return;
    }

    setIsGenerating(true);
    setGenerationStatus('Analyzing MCQs with AI...');
    setError(null);
    setSuccess(false);

    try {
      const apiKey = import.meta.env.VITE_API_KEY;
      if (!apiKey) {
        throw new Error("API key not configured. Please set VITE_API_KEY in your environment.");
      }

      const ai = new GoogleGenAI({ apiKey });
      const model = "gemini-3-flash-preview";

      const prompt = `
        Convert the following MCQ text into a STRICT JSON format.
        Each MCQ should be an object with keys: "Question", "OptionA", "OptionB", "OptionC", "OptionD".
        
        STRICT CLEANING RULES:
        1. Remove any leading question numbers (e.g., "1.", "Q1:", "8.") from the "Question" field.
        2. Remove any leading option labels (e.g., "(a)", "A.", "1)", "a.") from the Option fields.
        3. Ensure valid JSON only, no explanation text. Handle messy or inconsistent formatting gracefully.

        MCQ Text:
        ${inputText}
      `;

      const response = await ai.models.generateContent({
        model,
        contents: prompt,
        config: {
          responseMimeType: "application/json",
          responseSchema: {
            type: Type.ARRAY,
            items: {
              type: Type.OBJECT,
              properties: {
                Question: { type: Type.STRING },
                OptionA: { type: Type.STRING },
                OptionB: { type: Type.STRING },
                OptionC: { type: Type.STRING },
                OptionD: { type: Type.STRING },
              },
              required: ["Question", "OptionA", "OptionB", "OptionC", "OptionD"]
            }
          }
        }
      });

      setGenerationStatus('Parsing AI response...');
      const parsedMcqs: MCQ[] = JSON.parse(response.text || "[]");
      
      if (parsedMcqs.length === 0) {
        throw new Error("No MCQs found in the text. Please check your format.");
      }

      setGenerationStatus(`Generating ${parsedMcqs.length} slides...`);
      await createPPT(parsedMcqs);
      setSuccess(true);
      setGenerationStatus('');
    } catch (err: any) {
      console.error(err);
      setError(err.message || "An error occurred during generation.");
      setGenerationStatus('');
    } finally {
      setIsGenerating(false);
    }
  };

  const createPPT = async (data: MCQ[]) => {
    const pres = new pptxgen();

    pres.defineLayout({ name: 'MCQ_LAYOUT', width: cmToInches(SLIDE_WIDTH_CM), height: cmToInches(SLIDE_HEIGHT_CM) });
    pres.layout = 'MCQ_LAYOUT';

    // Define Master Slide for background optimization
    const masterProps: any = { title: 'MCQ_MASTER' };
    
    if (styles.backgroundImage) {
      masterProps.background = { data: styles.backgroundImage };
    } else if (styles.isGradient && styles.gradientColor) {
      // Note: pptxgenjs doesn't support gradient backgrounds in defineSlideMaster directly in some versions
      // but we can add a background shape to the master
      masterProps.objects = [
        { 
          rect: { 
            x: 0, y: 0, w: '100%', h: '100%', 
            fill: { 
              type: 'gradient', 
              color: styles.bgColor.replace('#', ''), 
              color2: styles.gradientColor.replace('#', ''), 
              angle: 45 
            } 
          } 
        }
      ];
    } else {
      masterProps.background = { color: styles.bgColor.replace('#', '') };
    }

    pres.defineSlideMaster(masterProps);

    data.forEach((mcq, index) => {
      const slide = pres.addSlide({ masterName: 'MCQ_MASTER' });
      const questionText = `${index + 1}. ${mcq.Question}`;
      
      // Question Textbox
      slide.addText(questionText, {
        x: cmToInches(layout.question.x),
        y: cmToInches(layout.question.y),
        w: cmToInches(layout.question.w),
        h: cmToInches(layout.question.h),
        color: styles.fontColor.replace('#', ''),
        fontSize: styles.fontSize,
        fontFace: styles.fontFamily,
        valign: 'middle',
        align: styles.isRTL ? 'right' : 'left',
        margin: [cmToInches(0.13), cmToInches(0.25), cmToInches(0.13), cmToInches(0.25)],
        autoFit: true
      });

      // Options Textbox
      const optionsData = [
        { text: `(a) ${mcq.OptionA}`, options: { breakLine: true } },
        { text: `(b) ${mcq.OptionB}`, options: { breakLine: true } },
        { text: `(c) ${mcq.OptionC}`, options: { breakLine: true } },
        { text: `(d) ${mcq.OptionD}`, options: { breakLine: true } }
      ];

      slide.addText(optionsData, {
        x: cmToInches(layout.options.x),
        y: cmToInches(layout.options.y),
        w: cmToInches(layout.options.w),
        h: cmToInches(layout.options.h),
        color: styles.fontColor.replace('#', ''),
        fontSize: styles.fontSize,
        fontFace: styles.fontFamily,
        valign: 'top',
        align: styles.isRTL ? 'right' : 'left',
        autoFit: true
      });
    });

    setGenerationStatus('Saving PowerPoint file...');
    await pres.writeFile({ fileName: `MCQ_Presentation_${new Date().getTime()}.pptx` });
  };

  return (
    <div className="min-h-screen bg-[#F0F2F5] text-[#1C1E21] font-sans">
      <div className="max-w-[1400px] mx-auto p-4 md:p-8">
        {/* Header */}
        <header className="mb-8 flex items-center justify-between">
          <div className="flex items-center gap-4">
            <div className="p-3 bg-indigo-600 text-white rounded-2xl shadow-lg shadow-indigo-200">
              <FileText size={28} />
            </div>
            <div>
              <h1 className="text-2xl font-bold tracking-tight text-gray-900">PPT Automation Tool</h1>
              <p className="text-sm text-gray-500">Interactive Visual Editor & AI Converter</p>
            </div>
          </div>
          <div className="flex items-center gap-3">
            <button
              onClick={handleGenerate}
              disabled={isGenerating}
              className={`px-6 py-2.5 rounded-xl font-bold flex items-center gap-2 transition-all shadow-md ${
                isGenerating 
                ? 'bg-gray-100 text-gray-400 cursor-not-allowed' 
                : 'bg-indigo-600 text-white hover:bg-indigo-700 active:scale-[0.98]'
              }`}
            >
              {isGenerating ? (
                <div className="flex flex-col items-end">
                  <div className="flex items-center gap-2">
                    <Loader2 className="animate-spin" size={18} />
                    <span>Processing...</span>
                  </div>
                  <span className="text-[10px] font-normal text-indigo-300 mt-0.5">{generationStatus}</span>
                </div>
              ) : (
                <>
                  <Download size={18} />
                  <span>Generate PPT</span>
                </>
              )}
            </button>
          </div>
        </header>

        <div className="grid grid-cols-1 lg:grid-cols-12 gap-8">
          {/* Left Column: Input & Preview */}
          <div className="lg:col-span-8 space-y-6">
            {/* Input Section */}
            <section className="bg-white rounded-3xl shadow-sm border border-gray-100 p-6">
              <div className="flex items-center justify-between mb-4">
                <label className="text-xs font-bold uppercase tracking-widest text-gray-400 flex items-center gap-2">
                  <Copy size={14} />
                  MCQ Input
                </label>
                <button onClick={() => setInputText('')} className="text-gray-400 hover:text-red-500 transition-colors">
                  <Trash2 size={16} />
                </button>
              </div>
              <textarea
                value={inputText}
                onChange={(e) => setInputText(e.target.value)}
                placeholder="Paste your MCQs here..."
                className="w-full h-40 p-4 bg-gray-50 border border-gray-200 rounded-2xl focus:ring-2 focus:ring-indigo-500 outline-none transition-all resize-none font-mono text-sm"
              />
            </section>

            {/* Interactive Preview Section */}
            <section className="bg-white rounded-3xl shadow-sm border border-gray-100 p-6 overflow-hidden">
              <div className="flex items-center justify-between mb-4">
                <label className="text-xs font-bold uppercase tracking-widest text-gray-400 flex items-center gap-2">
                  <Maximize size={14} />
                  Interactive Slide Preview
                </label>
                <div className="flex items-center gap-4">
                  <button 
                    onClick={() => handleTemplateChange(selectedTemplate)}
                    className="flex items-center gap-1.5 text-[10px] font-bold uppercase tracking-wider text-indigo-600 hover:text-indigo-700 transition-colors"
                  >
                    <RotateCcw size={12} />
                    Reset Layout
                  </button>
                  <div className="flex items-center gap-2 text-[10px] text-gray-400 font-mono">
                    <Move size={10} /> Drag to move | Resize corners
                  </div>
                </div>
              </div>

              <div 
                ref={previewRef}
                className="relative w-full aspect-[16/9] rounded-xl overflow-hidden shadow-inner border border-gray-200"
                style={{ 
                  backgroundColor: styles.bgColor,
                  backgroundImage: styles.backgroundImage 
                    ? `url(${styles.backgroundImage})` 
                    : styles.isGradient 
                      ? `linear-gradient(45deg, ${styles.bgColor}, ${styles.gradientColor})` 
                      : 'none',
                  backgroundSize: 'cover',
                  backgroundPosition: 'center'
                }}
              >
                {/* Question Box */}
                <Rnd
                  size={{ width: layout.question.w * scale, height: layout.question.h * scale }}
                  position={{ x: layout.question.x * scale, y: layout.question.y * scale }}
                  onDragStop={(e, d) => setLayout(prev => ({ ...prev, question: { ...prev.question, x: d.x / scale, y: d.y / scale } }))}
                  onResizeStop={(e, direction, ref, delta, position) => {
                    setLayout(prev => ({
                      ...prev,
                      question: {
                        x: position.x / scale,
                        y: position.y / scale,
                        w: parseFloat(ref.style.width) / scale,
                        h: parseFloat(ref.style.height) / scale
                      }
                    }));
                  }}
                  bounds="parent"
                  className="border-2 border-dashed border-indigo-400/50 hover:border-indigo-500 transition-colors cursor-move z-10"
                >
                  <div 
                    className={`w-full h-full flex items-center p-2 overflow-hidden ${styles.isRTL ? 'text-right' : 'text-left'}`}
                    dir={styles.isRTL ? 'rtl' : 'ltr'}
                    style={{ 
                      color: styles.fontColor, 
                      fontFamily: styles.fontFamily, 
                      fontSize: `${(styles.fontSize / 72) * (scale * 2.54)}px`, 
                      lineHeight: 1.2
                    }}
                  >
                    1. Sample Question Text?
                  </div>
                </Rnd>

                {/* Options Box */}
                <Rnd
                  size={{ width: layout.options.w * scale, height: layout.options.h * scale }}
                  position={{ x: layout.options.x * scale, y: layout.options.y * scale }}
                  onDragStop={(e, d) => setLayout(prev => ({ ...prev, options: { ...prev.options, x: d.x / scale, y: d.y / scale } }))}
                  onResizeStop={(e, direction, ref, delta, position) => {
                    setLayout(prev => ({
                      ...prev,
                      options: {
                        x: position.x / scale,
                        y: position.y / scale,
                        w: parseFloat(ref.style.width) / scale,
                        h: parseFloat(ref.style.height) / scale
                      }
                    }));
                  }}
                  bounds="parent"
                  className="border-2 border-dashed border-emerald-400/50 hover:border-emerald-500 transition-colors cursor-move"
                >
                  <div 
                    className={`w-full h-full p-2 overflow-hidden whitespace-pre-wrap ${styles.isRTL ? 'text-right' : 'text-left'}`}
                    dir={styles.isRTL ? 'rtl' : 'ltr'}
                    style={{ 
                      color: styles.fontColor, 
                      fontFamily: styles.fontFamily, 
                      fontSize: `${(styles.fontSize / 72) * (scale * 2.54)}px`,
                      lineHeight: 1.4
                    }}
                  >
                    (a) Option One&#10;(b) Option Two&#10;(c) Option Three&#10;(d) Option Four
                  </div>
                </Rnd>
              </div>
            </section>
          </div>

          {/* Right Column: Controls Sidebar */}
          <div className="lg:col-span-4 space-y-6">
            {/* Template Presets */}
            <section className="bg-white rounded-3xl shadow-sm border border-gray-100 p-6">
              <label className="text-xs font-bold uppercase tracking-widest text-gray-400 flex items-center gap-2 mb-4">
                <Layout size={14} />
                Template Presets
              </label>
              <div className="grid grid-cols-1 gap-2">
                {TEMPLATES.map(t => (
                  <button
                    key={t}
                    onClick={() => handleTemplateChange(t)}
                    className={`text-left px-4 py-3 rounded-xl text-sm font-medium transition-all border ${
                      selectedTemplate === t 
                      ? 'bg-indigo-50 border-indigo-200 text-indigo-700 shadow-sm' 
                      : 'bg-gray-50 border-gray-100 text-gray-600 hover:bg-gray-100'
                    }`}
                  >
                    {t}
                  </button>
                ))}
              </div>
            </section>

            {/* Style Controls */}
            <section className="bg-white rounded-3xl shadow-sm border border-gray-100 p-6 space-y-6">
              <label className="text-xs font-bold uppercase tracking-widest text-gray-400 flex items-center gap-2">
                <Settings size={14} />
                Styling Controls
              </label>

              {/* Typography */}
              <div className="space-y-4">
                <div className="flex items-center gap-2 text-xs font-bold text-gray-500">
                  <TypeIcon size={14} /> Typography
                </div>
                <div className="space-y-3">
                  <select
                    value={styles.fontFamily}
                    onChange={(e) => setStyles(prev => ({ ...prev, fontFamily: e.target.value }))}
                    className="w-full p-2.5 bg-gray-50 border border-gray-200 rounded-xl text-sm outline-none focus:ring-2 focus:ring-indigo-500"
                  >
                    <option value="Times New Roman">Times New Roman</option>
                    <option value="Calibri">Calibri</option>
                    <option value="Arial">Arial</option>
                    <option value="Adobe Devanagari">Adobe Devanagari</option>
                    <option value="Noto Sans Devanagari">Noto Sans Devanagari</option>
                    <option value="Jameel Noori Nastaleeq">Jameel Noori Nastaleeq</option>
                    <option value="Noto Nastaliq Urdu">Noto Nastaliq Urdu</option>
                  </select>

                  <div className="flex items-center justify-between px-2">
                    <span className="text-xs font-bold text-gray-500">RTL Mode (Urdu/Arabic)</span>
                    <button 
                      onClick={() => setStyles(prev => ({ ...prev, isRTL: !prev.isRTL }))}
                      className={`w-10 h-5 rounded-full transition-all relative ${styles.isRTL ? 'bg-indigo-600' : 'bg-gray-300'}`}
                    >
                      <div className={`absolute top-1 w-3 h-3 bg-white rounded-full transition-all ${styles.isRTL ? 'left-6' : 'left-1'}`} />
                    </button>
                  </div>
                  
                  <div className="space-y-1">
                    <div className="flex justify-between text-[10px] font-bold text-gray-400">
                      <span>FONT SIZE</span>
                      <span>{styles.fontSize}pt</span>
                    </div>
                    <input 
                      type="range" min="10" max="100" 
                      value={styles.fontSize}
                      onChange={(e) => setStyles(prev => ({ ...prev, fontSize: parseInt(e.target.value) }))}
                      className="w-full h-1.5 bg-gray-200 rounded-lg appearance-none cursor-pointer accent-indigo-600"
                    />
                  </div>

                  <div className="flex items-center justify-between p-2 bg-gray-50 rounded-xl border border-gray-100">
                    <span className="text-xs font-bold text-gray-500">Font Color</span>
                    <input 
                      type="color" 
                      value={styles.fontColor}
                      onChange={(e) => setStyles(prev => ({ ...prev, fontColor: e.target.value }))}
                      className="w-8 h-8 rounded-lg border-none cursor-pointer"
                    />
                  </div>
                </div>
              </div>

              {/* Background */}
              <div className="space-y-4 pt-4 border-t border-gray-100">
                <div className="flex items-center gap-2 text-xs font-bold text-gray-500">
                  <Palette size={14} /> Background
                </div>
                <div className="space-y-3">
                  <div className="flex items-center justify-between p-2 bg-gray-50 rounded-xl border border-gray-100">
                    <span className="text-xs font-bold text-gray-500">Base Color</span>
                    <input 
                      type="color" 
                      value={styles.bgColor}
                      onChange={(e) => setStyles(prev => ({ ...prev, bgColor: e.target.value }))}
                      className="w-8 h-8 rounded-lg border-none cursor-pointer"
                    />
                  </div>

                  <div className="flex items-center justify-between px-2">
                    <span className="text-xs font-bold text-gray-500">Enable Gradient</span>
                    <button 
                      onClick={() => setStyles(prev => ({ ...prev, isGradient: !prev.isGradient }))}
                      className={`w-10 h-5 rounded-full transition-all relative ${styles.isGradient ? 'bg-indigo-600' : 'bg-gray-300'}`}
                    >
                      <div className={`absolute top-1 w-3 h-3 bg-white rounded-full transition-all ${styles.isGradient ? 'left-6' : 'left-1'}`} />
                    </button>
                  </div>

                  {styles.isGradient && (
                    <div className="flex items-center justify-between p-2 bg-gray-50 rounded-xl border border-gray-100 animate-in fade-in slide-in-from-top-2">
                      <span className="text-xs font-bold text-gray-500">Gradient Color</span>
                      <input 
                        type="color" 
                        value={styles.gradientColor || '#000000'}
                        onChange={(e) => setStyles(prev => ({ ...prev, gradientColor: e.target.value }))}
                        className="w-8 h-8 rounded-lg border-none cursor-pointer"
                      />
                    </div>
                  )}

                  <div className="space-y-3 pt-2">
                    <div className="flex items-center justify-between">
                      <span className="text-xs font-bold text-gray-500">Background Image</span>
                      {styles.backgroundImage && (
                        <button 
                          onClick={() => setStyles(prev => ({ ...prev, backgroundImage: undefined }))}
                          className="text-red-500 hover:text-red-700 transition-colors"
                          title="Remove Image"
                        >
                          <X size={14} />
                        </button>
                      )}
                    </div>
                    
                    {!styles.backgroundImage ? (
                      <label className="flex flex-col items-center justify-center w-full h-24 border-2 border-dashed border-gray-200 rounded-xl cursor-pointer hover:bg-gray-50 hover:border-indigo-300 transition-all group">
                        <div className="flex flex-col items-center justify-center pt-5 pb-6">
                          <ImageIcon className="text-gray-400 group-hover:text-indigo-500 mb-2" size={20} />
                          <p className="text-[10px] text-gray-500 font-bold uppercase tracking-wider">Upload PNG/JPG</p>
                        </div>
                        <input 
                          type="file" 
                          className="hidden" 
                          accept="image/*"
                          onChange={(e) => {
                            const file = e.target.files?.[0];
                            if (file) {
                              const reader = new FileReader();
                              reader.onloadend = () => {
                                setStyles(prev => ({ ...prev, backgroundImage: reader.result as string }));
                              };
                              reader.readAsDataURL(file);
                            }
                          }}
                        />
                      </label>
                    ) : (
                      <div className="relative w-full h-24 rounded-xl overflow-hidden border border-gray-200 shadow-sm">
                        <img 
                          src={styles.backgroundImage} 
                          alt="Background Preview" 
                          className="w-full h-full object-cover"
                          referrerPolicy="no-referrer"
                        />
                        <div className="absolute inset-0 bg-black/20 flex items-center justify-center opacity-0 hover:opacity-100 transition-opacity">
                           <p className="text-[10px] text-white font-bold uppercase tracking-widest">Image Active</p>
                        </div>
                      </div>
                    )}
                  </div>
                </div>
              </div>
            </section>

            {/* Feedback & Status */}
            <AnimatePresence>
              {error && (
                <motion.div initial={{ opacity: 0, y: 10 }} animate={{ opacity: 1, y: 0 }} exit={{ opacity: 0, y: 10 }} className="bg-red-50 border border-red-100 text-red-700 p-4 rounded-2xl flex items-start gap-3">
                  <AlertCircle className="shrink-0 mt-0.5" size={16} />
                  <p className="text-xs">{error}</p>
                </motion.div>
              )}
              {success && (
                <motion.div initial={{ opacity: 0, y: 10 }} animate={{ opacity: 1, y: 0 }} exit={{ opacity: 0, y: 10 }} className="bg-green-50 border border-green-100 text-green-700 p-4 rounded-2xl flex items-start gap-3">
                  <CheckCircle2 className="shrink-0 mt-0.5" size={16} />
                  <p className="text-xs font-bold">PPT Generated Successfully!</p>
                </motion.div>
              )}
            </AnimatePresence>
          </div>
        </div>

        <footer className="mt-12 text-center text-gray-400 text-[10px] uppercase tracking-[0.2em]">
          AI Studio Build • Gemini AI • pptxgenjs
        </footer>
      </div>
    </div>
  );
}
