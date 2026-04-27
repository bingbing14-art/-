import React, { useState, useRef } from 'react';
import { Upload, FileText, Printer, Wand2, Plus, Trash2, GripVertical, Settings2, Download } from 'lucide-react';
import { GoogleGenAI, Type } from '@google/genai';
import * as mammoth from 'mammoth';
import { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, AlignmentType, BorderStyle, ShadingType } from "docx";

// --- Interfaces ---
interface LessonPlanData {
  header: {
    section: string;
    domain: string;
    content: string;
    week: string;
    duration: string;
    teacher: string;
    level: string;
    memoNumber: string;
  };
  objectives: string[];
  references: string[];
  stages: {
    name: string;
    duration: string;
    activities: string;
    evaluation: string;
  }[];
}

interface UploadedFile {
  type: 'text' | 'inlineData';
  mimeType?: string;
  data: string;
  name: string;
}

// --- Initial Data (Matches the provided image) ---
const initialData: LessonPlanData = {
  header: {
    section: 'المقطع السادس : التلوث البيئي',
    domain: 'الميدان : قواعد اللغة',
    content: 'المحتوى المعرفي : الجملة الفعلية الواقعة مضافا إليه (1) (2)',
    week: 'الأسبوع : الأول',
    duration: 'زمن الإنجاز : 45 د',
    teacher: 'الأستاذ : صالح عيواز',
    level: 'الفئة 4 م',
    memoNumber: 'المذكرة :',
  },
  objectives: [
    '* يتعرّف المتعلّم على الجملة الواقعة مضافا إليه ويُعربها إعرابًا صحيحًا .',
    '* يُميّز الجملة المضافة ويُحدّد أنواعها .'
  ],
  references: [
    '- نص القراءة ص 110',
    '- السبورة .'
  ],
  stages: [
    {
      name: 'الانطلاق',
      duration: '02',
      activities: '**أتهيأ :** إليكم الجملة : احذر تلويث. هل المعنى تام ؟ ج : لا . أضيفوا الآن كلمة المياه .\n** هل أتمت الكلمة التي أضفناها المعنى ؟ نعم . ما دام أضفناها ما إعرابها ؟ ج : م إليه .\n** سبق وأن تعرّفتم على المضاف إليه المفرد ، واليوم سنتعرّف عليه حين يكون جملة .',
      evaluation: 'تشخيصي :\nيُعدّد أنواع\nالمضاف إليه'
    },
    {
      name: '~ وضعية بناء التعلمات ~',
      duration: '03',
      activities: '**الوضعية الجزئية الأولى :**\n** الأمثلة :\n**أ**\n1 - لقد اعتقدناه بعيدًا عنّا فإذا ( هو في عقر دارنا ) .\n2 - تموت ملايين الأسماك حين ( تتلوّث مياه البحار ) .\n**ب**\n1 - ما زال الإنسانُ يلوّث البيئة إلى حدّ ( أنّه شوّهها ) .\n2 - نتجنّب أسباب التلوّث مخافة ( أن تهلكنا ) .\n3 - يتوجّب علينا أن نبني بلادًا نظيفة دُون ( أن نحفر قبورًا لأنفسنا ) .\n\n1 - **قراءة أنموذجية للأمثلة :**\n2 - **يقرأ المتعلّمون المثال :** يقرؤه أجود المتعلّمين أداءً تأسيًا بالأستاذ .\n3 - **يُناقشون لاكتشاف الظاهرة اللغوية والاستنتاج :**\n** تأمّلوا مثالي الطائفة ( أ ) .\n1 - ما نوع الجمل الواقعة بين قوسين فيهما . ج : ( هو في ... اسمية ) ( تتلوّث ... فعلية ) .\n2 - هل يتمّ المعنى بحذفهما ؟ ج : لا ، يجب أن نضيفهما حتّى يتمّ المعنى .\n3 - إلام أضيفت هاتان الجملتان ؟ ج : إذا ، حين على التوالي .\n4 - ما دلالة " إذا " و " حين " ؟ ج : ظروف .\n** ماذا تستنتجون ؟\n\n[box]**الجملة المضافة :** تقع الجملة الفرعية **مضافا إليه** إذا أضيفت إلى **الظروف** وتكون :\n[ ... ثاني اثنين إذ ( هما في الغار ) إذ ( يقول لصاحبه ... ) ]\nاسمية فعلية\n** الجمل بعد الظروف ضيوف ( ضيوف = جمع مضاف إليه )\n** من الظروف : إذ ، إذا ، حين ، يوم ، ليلة ، ساعة ، مذ ، منذ ، حيث ، لمّا ...[/box]',
      evaluation: 'مرحلي :\n\n1 - يدوّن الأمثلة\n\n2 - يقرأ قراءة إعرابية صحيحة متأسيا بالأستاذ\n\n3 - يناقش ويُبدي رأيه\n\n4 - يتعرّف على الجملة المضافة\nأ - الاسمية\nب - الفعلية'
    }
  ]
};

// --- Formatter ---
const renderFormattedText = (text: string) => {
  if (!text) return null;
  
  const parts = text.split(/(\[box\].*?\[\/box\])/gs);
  
  return parts.map((part, index) => {
    if (part.startsWith('[box]') && part.endsWith('[/box]')) {
      const innerText = part.slice(5, -6);
      return (
        <div key={index} className="border border-blue-800 rounded p-2 my-2 bg-blue-50/30">
          {renderLines(innerText)}
        </div>
      );
    }
    return <div key={index}>{renderLines(part)}</div>;
  });
};

const renderLines = (text: string) => {
  return text.split('\n').map((line, i) => {
    const parts = line.split(/(\*\*.*?\*\*|__.*?__)/g);
    return (
      <div key={i} className="min-h-[1.5em] leading-relaxed">
        {parts.map((part, j) => {
          if (part.startsWith('**') && part.endsWith('**')) {
            return <strong key={j} className="text-red-700 font-bold">{part.slice(2, -2)}</strong>;
          }
          if (part.startsWith('__') && part.endsWith('__')) {
            return <u key={j} className="text-blue-800">{part.slice(2, -2)}</u>;
          }
          return <span key={j}>{part}</span>;
        })}
      </div>
    );
  });
};

// --- Docx Exporter Helpers ---
const createRun = (text: string, bold: boolean = false, color?: string, underline?: boolean) => {
  return new TextRun({
    text,
    rightToLeft: true,
    bold: bold,
    color: color,
    underline: underline ? {} : undefined,
    size: 24, // 12pt
    font: "Arial",
  });
};

const parseLineToRuns = (line: string) => {
  const runs: TextRun[] = [];
  const parts = line.split(/(\*\*.*?\*\*|__.*?__)/g);
  parts.forEach(p => {
    if (p.startsWith('**') && p.endsWith('**')) {
      runs.push(createRun(p.slice(2, -2), true, "CC0000"));
    } else if (p.startsWith('__') && p.endsWith('__')) {
      runs.push(createRun(p.slice(2, -2), false, "0000AA", true));
    } else if (p) {
      runs.push(createRun(p, false));
    }
  });
  return runs;
};

const processTextToParagraphs = (text: string) => {
  if (!text) return [];
  const parts = text.split(/(\[box\].*?\[\/box\])/gs);
  const paragraphs: Paragraph[] = [];

  parts.forEach(part => {
    if (part.startsWith('[box]') && part.endsWith('[/box]')) {
      const innerText = part.slice(5, -6);
      const lines = innerText.split('\n');
      lines.forEach((line, index) => {
        paragraphs.push(
          new Paragraph({
            children: parseLineToRuns(line),
            bidi: true,
            alignment: AlignmentType.RIGHT,
            spacing: { after: 120 },
            border: {
              top: index === 0 ? { color: "0000AA", space: 1, style: BorderStyle.SINGLE, size: 6 } : undefined,
              bottom: index === lines.length - 1 ? { color: "0000AA", space: 1, style: BorderStyle.SINGLE, size: 6 } : undefined,
              left: { color: "0000AA", space: 1, style: BorderStyle.SINGLE, size: 6 },
              right: { color: "0000AA", space: 1, style: BorderStyle.SINGLE, size: 6 },
            },
            shading: { type: ShadingType.CLEAR, fill: "E6F0FF" }
          })
        );
      });
    } else {
      const lines = part.split('\n');
      lines.forEach(line => {
        if (line.trim() || lines.length > 1) {
          paragraphs.push(
            new Paragraph({
              children: parseLineToRuns(line),
              bidi: true,
              alignment: AlignmentType.RIGHT,
              spacing: { after: 120 }
            })
          );
        }
      });
    }
  });
  return paragraphs;
};

// --- Preview Component ---
const LessonPlanPreview = ({ data }: { data: LessonPlanData }) => {
  return (
    <div className="font-arabic-serif text-black bg-white w-full h-full" dir="rtl">
      {/* Header Section */}
      <div className="border-2 border-black rounded-lg p-1 mb-2">
        <div className="flex justify-between items-stretch text-center font-bold text-sm">
          {/* Right */}
          <div className="w-1/3 border border-black rounded p-2 flex flex-col justify-center gap-1">
            <div>{data.header.section}</div>
            <div>{data.header.domain}</div>
            <div>{data.header.content}</div>
          </div>
          {/* Middle */}
          <div className="w-1/3 border border-black rounded p-2 mx-1 flex flex-col justify-center gap-1">
            <div>{data.header.week}</div>
            <div>{data.header.duration}</div>
            <div>{data.header.teacher}</div>
          </div>
          {/* Left */}
          <div className="w-1/4 border border-black rounded p-2 flex flex-col justify-center gap-1 relative">
            <div className="absolute top-0 right-0 bottom-0 w-8 border-l border-black flex items-center justify-center [writing-mode:vertical-rl] rotate-180 text-xs">
              المذكرة :
            </div>
            <div className="pr-8">
              <div>{data.header.level}</div>
              <div className="mt-2 text-lg">{data.header.memoNumber}</div>
            </div>
          </div>
        </div>
      </div>

      {/* Objectives & References */}
      <div className="flex border-2 border-black rounded-lg mb-2 overflow-hidden text-sm">
        <div className="w-2/3 p-2 border-l-2 border-black">
          <h3 className="text-red-700 font-bold mb-1 underline decoration-red-700 underline-offset-4">الأهداف التعلمية :</h3>
          <ul className="list-none space-y-1">
            {data.objectives?.map((o, i) => <li key={i}>{o}</li>)}
          </ul>
        </div>
        <div className="w-1/3 p-2 relative">
           <div className="absolute top-1 right-1">
             <span className="text-xl">📌</span>
           </div>
          <div className="pr-6">
            <h3 className="text-red-700 font-bold mb-1 underline decoration-red-700 underline-offset-4">السندات :</h3>
            <ul className="list-none space-y-1">
              {data.references?.map((r, i) => <li key={i}>{r}</li>)}
            </ul>
          </div>
        </div>
      </div>

      {/* Main Table */}
      <table className="w-full border-collapse border-2 border-black text-sm">
        <thead>
          <tr>
            <th className="border-2 border-black p-1 w-20">المراحل</th>
            <th className="border-2 border-black p-1 w-12">
              <span className="text-xl">⏱</span>
            </th>
            <th className="border-2 border-black p-1">الوضعيات التعليمية التعلمية</th>
            <th className="border-2 border-black p-1 w-32">التقويم</th>
          </tr>
        </thead>
        <tbody>
          {data.stages?.map((stage, i) => (
            <tr key={i}>
              <td className="border-2 border-black p-2 text-center font-bold align-middle">
                {stage.name.includes('~') ? (
                  <div className="[writing-mode:vertical-rl] rotate-180 mx-auto whitespace-nowrap">
                    {stage.name.replace(/~/g, '').trim()}
                  </div>
                ) : (
                  <div>{stage.name}</div>
                )}
              </td>
              <td className="border-2 border-black p-1 text-center text-red-700 font-bold underline decoration-red-700 underline-offset-4 align-top pt-4">
                {stage.duration}
              </td>
              <td className="border-2 border-black p-2 align-top">
                {renderFormattedText(stage.activities)}
              </td>
              <td className="border-2 border-black p-2 align-top text-center text-sm">
                {renderFormattedText(stage.evaluation)}
              </td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
};

// --- Main App ---
export default function App() {
  const [planData, setPlanData] = useState<LessonPlanData>(initialData);
  const [isGenerating, setIsGenerating] = useState(false);
  const [sourceText, setSourceText] = useState('');
  const [uploadedFile, setUploadedFile] = useState<UploadedFile | null>(null);
  const [error, setError] = useState('');
  const fileInputRef = useRef<HTMLInputElement>(null);

  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setError('');

    if (file.type.startsWith('image/') || file.type === 'application/pdf') {
      const reader = new FileReader();
      reader.onload = (event) => {
        const base64 = (event.target?.result as string).split(',')[1];
        setUploadedFile({
          type: 'inlineData',
          mimeType: file.type,
          data: base64,
          name: file.name
        });
      };
      reader.readAsDataURL(file);
    } else if (file.name.endsWith('.docx')) {
      const reader = new FileReader();
      reader.onload = async (event) => {
        const arrayBuffer = event.target?.result as ArrayBuffer;
        try {
          const result = await mammoth.extractRawText({ arrayBuffer });
          setUploadedFile({
            type: 'text',
            data: result.value,
            name: file.name
          });
        } catch (err) {
          console.error(err);
          setError('فشل في قراءة ملف Word.');
        }
      };
      reader.readAsArrayBuffer(file);
    } else {
      const reader = new FileReader();
      reader.onload = (event) => {
        setUploadedFile({
          type: 'text',
          data: event.target?.result as string,
          name: file.name
        });
      };
      reader.readAsText(file);
    }
    
    // Reset file input
    if (fileInputRef.current) {
      fileInputRef.current.value = '';
    }
  };

  const generatePlan = async () => {
    if (!sourceText.trim() && !uploadedFile) {
      setError('يرجى إدخال نص الدرس أو رفع ملف أولاً.');
      return;
    }
    setError('');
    setIsGenerating(true);
    try {
      const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });
      
      const parts: any[] = [];
      
      if (sourceText.trim()) {
        parts.push({ text: `قم بإنشاء مذكرة تربوية بناءً على هذا المحتوى:\n\n${sourceText}` });
      } else {
        parts.push({ text: `قم بإنشاء مذكرة تربوية بناءً على محتوى الملف المرفق.` });
      }

      if (uploadedFile) {
        if (uploadedFile.type === 'inlineData') {
          parts.push({
            inlineData: {
              data: uploadedFile.data,
              mimeType: uploadedFile.mimeType!
            }
          });
        } else if (uploadedFile.type === 'text') {
          parts.push({
            text: `\n\nمحتوى الملف المرفق (${uploadedFile.name}):\n${uploadedFile.data}`
          });
        }
      }

      const response = await ai.models.generateContent({
        model: 'gemini-3.1-pro-preview',
        contents: { parts },
        config: {
          maxOutputTokens: 4096,
          systemInstruction: `أنت خبير تربوي جزائري. مهمتك هي تحويل محتوى الدرس المقدم إلى هيكل "مذكرة تربوية" (Lesson Plan) بصيغة JSON.

**تعليمات هامة جداً:**
1. استخرج المعلومات بدقة وبشكل موجز ومختصر.
2. تجنب الإطالة، ولا تقم بتكرار الجمل أبداً.
3. اكتب المعلومات الأساسية والعملية فقط لكل حقل.
4. لا تضع نصوصاً طويلة جداً في أي حقل.

يجب أن يكون الـ JSON بالهيكل التالي:
{
  "header": {
    "section": "المقطع (مثال: المقطع السادس: التلوث البيئي)",
    "domain": "الميدان (مثال: قواعد اللغة)",
    "content": "المحتوى المعرفي (عنوان الدرس)",
    "week": "الأسبوع",
    "duration": "زمن الإنجاز (مثال: 45 د)",
    "teacher": "اسم الأستاذ",
    "level": "الفئة / المستوى (مثال: 4 م)",
    "memoNumber": "رقم المذكرة"
  },
  "objectives": ["الهدف الأول", "الهدف الثاني"],
  "references": ["السند الأول", "السند الثاني"],
  "stages": [
    {
      "name": "اسم المرحلة (مثال: الانطلاق، بناء التعلمات، استثمار المكتسبات). استخدم علامة ~ قبل وبعد الاسم إذا أردت أن يكتب عمودياً (مثال: ~ وضعية بناء التعلمات ~)",
      "duration": "المدة بالدقائق (رقم فقط، مثال: 05)",
      "activities": "تفاصيل الوضعيات التعليمية التعلمية بشكل مختصر. استخدم علامات التنسيق **النص** لجعل النص غامقاً وملوناً بالأحمر (مثل الأمثلة أو العناوين الفرعية). استخدم [box]النص[/box] لوضع النص داخل إطار. استخدم أسطر جديدة لفصل الأفكار.",
      "evaluation": "التقويم (مثال: تشخيصي، تكويني، ختامي) بشكل مختصر"
    }
  ]
}
استخرج المعلومات بدقة وإيجاز شديد من النص المقدم. إذا لم تتوفر معلومات معينة، اتركها فارغة أو ضع تخميناً منطقياً.`,
          responseMimeType: 'application/json',
          responseSchema: {
            type: Type.OBJECT,
            properties: {
              header: {
                type: Type.OBJECT,
                properties: {
                  section: { type: Type.STRING },
                  domain: { type: Type.STRING },
                  content: { type: Type.STRING },
                  week: { type: Type.STRING },
                  duration: { type: Type.STRING },
                  teacher: { type: Type.STRING },
                  level: { type: Type.STRING },
                  memoNumber: { type: Type.STRING },
                }
              },
              objectives: { type: Type.ARRAY, items: { type: Type.STRING } },
              references: { type: Type.ARRAY, items: { type: Type.STRING } },
              stages: {
                type: Type.ARRAY,
                items: {
                  type: Type.OBJECT,
                  properties: {
                    name: { type: Type.STRING },
                    duration: { type: Type.STRING },
                    activities: { type: Type.STRING },
                    evaluation: { type: Type.STRING },
                  }
                }
              }
            }
          }
        }
      });
      
      if (response.text) {
        try {
          const parsed = JSON.parse(response.text) as Partial<LessonPlanData>;
          setPlanData({
            header: parsed.header || initialData.header,
            objectives: parsed.objectives || [],
            references: parsed.references || [],
            stages: parsed.stages || []
          });
        } catch (parseError) {
          console.error('JSON Parse Error:', parseError);
          console.error('Raw AI Response:', response.text);
          setError('حدث خطأ أثناء تحليل استجابة الذكاء الاصطناعي. قد يكون النص طويلاً جداً أو غير مكتمل. يرجى المحاولة مرة أخرى.');
        }
      }
    } catch (err) {
      console.error(err);
      setError('حدث خطأ أثناء توليد المذكرة. يرجى المحاولة مرة أخرى.');
    } finally {
      setIsGenerating(false);
    }
  };

  const handlePrint = () => {
    window.print();
  };

  const handleExportWord = async () => {
    try {
      const doc = new Document({
        sections: [
          {
            properties: {},
            children: [
              new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                rows: [
                  new TableRow({
                    children: [
                      new TableCell({
                        width: { size: 33, type: WidthType.PERCENTAGE },
                        children: [
                          new Paragraph({ children: [createRun(`الفئة: ${planData.header.level}`)], bidi: true, alignment: AlignmentType.LEFT }),
                          new Paragraph({ children: [createRun(`المذكرة: ${planData.header.memoNumber}`)], bidi: true, alignment: AlignmentType.LEFT }),
                        ],
                      }),
                      new TableCell({
                        width: { size: 33, type: WidthType.PERCENTAGE },
                        children: [
                          new Paragraph({ children: [createRun(planData.header.week)], bidi: true, alignment: AlignmentType.CENTER }),
                          new Paragraph({ children: [createRun(planData.header.duration)], bidi: true, alignment: AlignmentType.CENTER }),
                          new Paragraph({ children: [createRun(planData.header.teacher)], bidi: true, alignment: AlignmentType.CENTER }),
                        ],
                      }),
                      new TableCell({
                        width: { size: 34, type: WidthType.PERCENTAGE },
                        children: [
                          new Paragraph({ children: [createRun(planData.header.section)], bidi: true, alignment: AlignmentType.RIGHT }),
                          new Paragraph({ children: [createRun(planData.header.domain)], bidi: true, alignment: AlignmentType.RIGHT }),
                          new Paragraph({ children: [createRun(planData.header.content)], bidi: true, alignment: AlignmentType.RIGHT }),
                        ],
                      }),
                    ],
                  }),
                ],
              }),
              new Paragraph({ text: "" }),
              new Table({
                  width: { size: 100, type: WidthType.PERCENTAGE },
                  rows: [
                    new TableRow({
                       children: [
                           new TableCell({
                             width: { size: 34, type: WidthType.PERCENTAGE },
                             children: [
                                new Paragraph({ children: [createRun("السندات :", true, "CC0000", true)], bidi: true, alignment: AlignmentType.RIGHT }),
                                ...(planData.references || []).map(r => new Paragraph({ children: [createRun(r)], bidi: true, alignment: AlignmentType.RIGHT }))
                             ]
                           }),
                           new TableCell({
                             width: { size: 66, type: WidthType.PERCENTAGE },
                             children: [
                                new Paragraph({ children: [createRun("الأهداف التعلمية :", true, "CC0000", true)], bidi: true, alignment: AlignmentType.RIGHT }),
                                ...(planData.objectives || []).map(o => new Paragraph({ children: [createRun(o)], bidi: true, alignment: AlignmentType.RIGHT }))
                             ]
                           }),
                       ]
                    })
                  ]
              }),
              new Paragraph({ text: "" }),
              new Table({
                width: { size: 100, type: WidthType.PERCENTAGE },
                rows: [
                  new TableRow({
                    children: [
                      new TableCell({ children: [new Paragraph({ children: [createRun("التقويم", true)], bidi: true, alignment: AlignmentType.CENTER })], width: { size: 20, type: WidthType.PERCENTAGE } }),
                      new TableCell({ children: [new Paragraph({ children: [createRun("الوضعيات التعليمية التعلمية", true)], bidi: true, alignment: AlignmentType.CENTER })], width: { size: 55, type: WidthType.PERCENTAGE } }),
                      new TableCell({ children: [new Paragraph({ children: [createRun("المدة", true)], bidi: true, alignment: AlignmentType.CENTER })], width: { size: 10, type: WidthType.PERCENTAGE } }),
                      new TableCell({ children: [new Paragraph({ children: [createRun("المراحل", true)], bidi: true, alignment: AlignmentType.CENTER })], width: { size: 15, type: WidthType.PERCENTAGE } }),
                    ],
                  }),
                  ...(planData.stages || []).map(stage => {
                    return new TableRow({
                      children: [
                        new TableCell({ children: processTextToParagraphs(stage.evaluation) }),
                        new TableCell({ children: processTextToParagraphs(stage.activities) }),
                        new TableCell({ children: [new Paragraph({ children: [createRun(stage.duration, true, "CC0000", true)], bidi: true, alignment: AlignmentType.CENTER })] }),
                        new TableCell({ children: [new Paragraph({ children: [createRun(stage.name.replace(/~/g, '').trim(), true)], bidi: true, alignment: AlignmentType.CENTER })] }),
                      ],
                    });
                  }),
                ],
              }),
            ],
          },
        ],
      });

      const blob = await Packer.toBlob(doc);
      const url = window.URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "مذكرة_الدرس.docx";
      a.click();
      window.URL.revokeObjectURL(url);
    } catch (err) {
      console.error("Error generating docx", err);
      setError("تعذر إنشاء ملف Word");
    }
  };

  return (
    <div className="min-h-screen bg-stone-100 font-arabic text-slate-800" dir="rtl">
      {/* Top Navigation - No Print */}
      <nav className="bg-white border-b border-slate-200 px-6 py-4 flex justify-between items-center no-print sticky top-0 z-10 shadow-sm">
        <div className="flex items-center gap-3">
          <div className="bg-blue-600 text-white p-2 rounded-lg">
            <FileText size={24} />
          </div>
          <h1 className="text-xl font-bold text-slate-800">مُنشئ المذكرات التربوية</h1>
        </div>
        <div className="flex gap-2">
          <button
            onClick={handleExportWord}
            className="flex items-center gap-2 bg-blue-600 hover:bg-blue-700 text-white px-4 py-2 rounded-lg transition-colors font-medium"
          >
            <Download size={18} />
            <span className="hidden sm:inline">تصدير Word</span>
          </button>
          <button
            onClick={handlePrint}
            className="flex items-center gap-2 bg-slate-800 hover:bg-slate-700 text-white px-4 py-2 rounded-lg transition-colors font-medium"
          >
            <Printer size={18} />
            <span className="hidden sm:inline">طباعة</span>
          </button>
        </div>
      </nav>

      <div className="max-w-[1600px] mx-auto p-4 lg:p-6 flex flex-col lg:flex-row gap-6">
        
        {/* Sidebar / Editor - No Print */}
        <div className="w-full lg:w-[400px] xl:w-[450px] shrink-0 flex flex-col gap-4 no-print">
          
          {/* AI Generation Card */}
          <div className="bg-white rounded-xl shadow-sm border border-slate-200 overflow-hidden">
            <div className="bg-blue-50 border-b border-blue-100 p-4 flex items-center gap-2">
              <Wand2 className="text-blue-600" size={20} />
              <h2 className="font-bold text-blue-900">التوليد بالذكاء الاصطناعي</h2>
            </div>
            <div className="p-4 flex flex-col gap-4">
              <p className="text-sm text-slate-600">
                قم برفع ملف الدرس (صورة، PDF، Word، نص) أو الصق المحتوى هنا ليقوم الذكاء الاصطناعي بتنظيمه في المذكرة.
              </p>
              
              <div className="flex flex-col gap-2">
                <div className="flex gap-2">
                  <input
                    type="file"
                    accept=".txt,.md,.pdf,image/*,.docx"
                    className="hidden"
                    ref={fileInputRef}
                    onChange={handleFileUpload}
                  />
                  <button
                    onClick={() => fileInputRef.current?.click()}
                    className="flex-1 flex items-center justify-center gap-2 border border-slate-300 hover:bg-slate-50 text-slate-700 px-4 py-2 rounded-lg transition-colors text-sm font-medium"
                  >
                    <Upload size={16} />
                    <span>رفع ملف (صورة، PDF، Word، نص)</span>
                  </button>
                </div>
                {uploadedFile && (
                  <div className="flex items-center justify-between bg-blue-50 border border-blue-100 p-2 rounded-lg text-sm">
                    <span className="truncate text-blue-800 font-medium" dir="ltr">{uploadedFile.name}</span>
                    <button 
                      onClick={() => setUploadedFile(null)}
                      className="text-red-500 hover:bg-red-50 p-1 rounded"
                      title="حذف الملف"
                    >
                      <Trash2 size={14} />
                    </button>
                  </div>
                )}
              </div>

              <textarea
                value={sourceText}
                onChange={(e) => setSourceText(e.target.value)}
                placeholder="أو الصق محتوى الدرس هنا..."
                className="w-full h-32 p-3 border border-slate-300 rounded-lg focus:ring-2 focus:ring-blue-500 focus:border-blue-500 outline-none resize-none text-sm"
              />

              {error && <div className="text-red-600 text-sm bg-red-50 p-2 rounded">{error}</div>}

              <button
                onClick={generatePlan}
                disabled={isGenerating}
                className="w-full flex items-center justify-center gap-2 bg-blue-600 hover:bg-blue-700 disabled:bg-blue-400 text-white px-4 py-3 rounded-lg transition-colors font-bold"
              >
                {isGenerating ? (
                  <span className="animate-pulse">جاري التوليد...</span>
                ) : (
                  <>
                    <Wand2 size={18} />
                    <span>توليد المذكرة</span>
                  </>
                )}
              </button>
            </div>
          </div>

          {/* Manual Editor Card */}
          <div className="bg-white rounded-xl shadow-sm border border-slate-200 overflow-hidden flex-1 flex flex-col min-h-0">
            <div className="bg-slate-50 border-b border-slate-200 p-4 flex items-center gap-2">
              <Settings2 className="text-slate-600" size={20} />
              <h2 className="font-bold text-slate-800">التعديل اليدوي</h2>
            </div>
            <div className="p-4 overflow-y-auto flex-1 flex flex-col gap-6">
              
              {/* Header Info */}
              <div className="space-y-3">
                <h3 className="font-bold text-slate-700 border-b pb-2">معلومات الترويسة</h3>
                <div className="grid grid-cols-2 gap-3">
                  <input type="text" value={planData.header.section} onChange={e => setPlanData({...planData, header: {...planData.header, section: e.target.value}})} className="border p-2 rounded text-sm" placeholder="المقطع" />
                  <input type="text" value={planData.header.domain} onChange={e => setPlanData({...planData, header: {...planData.header, domain: e.target.value}})} className="border p-2 rounded text-sm" placeholder="الميدان" />
                  <input type="text" value={planData.header.content} onChange={e => setPlanData({...planData, header: {...planData.header, content: e.target.value}})} className="border p-2 rounded text-sm col-span-2" placeholder="المحتوى المعرفي" />
                  <input type="text" value={planData.header.week} onChange={e => setPlanData({...planData, header: {...planData.header, week: e.target.value}})} className="border p-2 rounded text-sm" placeholder="الأسبوع" />
                  <input type="text" value={planData.header.duration} onChange={e => setPlanData({...planData, header: {...planData.header, duration: e.target.value}})} className="border p-2 rounded text-sm" placeholder="زمن الإنجاز" />
                  <input type="text" value={planData.header.teacher} onChange={e => setPlanData({...planData, header: {...planData.header, teacher: e.target.value}})} className="border p-2 rounded text-sm" placeholder="الأستاذ" />
                  <input type="text" value={planData.header.level} onChange={e => setPlanData({...planData, header: {...planData.header, level: e.target.value}})} className="border p-2 rounded text-sm" placeholder="الفئة" />
                  <input type="text" value={planData.header.memoNumber} onChange={e => setPlanData({...planData, header: {...planData.header, memoNumber: e.target.value}})} className="border p-2 rounded text-sm col-span-2" placeholder="رقم المذكرة" />
                </div>
              </div>

              {/* Objectives */}
              <div className="space-y-3">
                <div className="flex justify-between items-center border-b pb-2">
                  <h3 className="font-bold text-slate-700">الأهداف التعلمية</h3>
                  <button onClick={() => setPlanData({...planData, objectives: [...(planData.objectives || []), '']})} className="text-blue-600 hover:bg-blue-50 p-1 rounded"><Plus size={16}/></button>
                </div>
                {planData.objectives?.map((obj, i) => (
                  <div key={i} className="flex gap-2">
                    <input type="text" value={obj} onChange={e => {
                      const newObjs = [...(planData.objectives || [])];
                      newObjs[i] = e.target.value;
                      setPlanData({...planData, objectives: newObjs});
                    }} className="flex-1 border p-2 rounded text-sm" />
                    <button onClick={() => {
                      const newObjs = (planData.objectives || []).filter((_, idx) => idx !== i);
                      setPlanData({...planData, objectives: newObjs});
                    }} className="text-red-500 hover:bg-red-50 p-2 rounded"><Trash2 size={16}/></button>
                  </div>
                ))}
              </div>

              {/* References */}
              <div className="space-y-3">
                <div className="flex justify-between items-center border-b pb-2">
                  <h3 className="font-bold text-slate-700">السندات</h3>
                  <button onClick={() => setPlanData({...planData, references: [...(planData.references || []), '']})} className="text-blue-600 hover:bg-blue-50 p-1 rounded"><Plus size={16}/></button>
                </div>
                {planData.references?.map((ref, i) => (
                  <div key={i} className="flex gap-2">
                    <input type="text" value={ref} onChange={e => {
                      const newRefs = [...(planData.references || [])];
                      newRefs[i] = e.target.value;
                      setPlanData({...planData, references: newRefs});
                    }} className="flex-1 border p-2 rounded text-sm" />
                    <button onClick={() => {
                      const newRefs = (planData.references || []).filter((_, idx) => idx !== i);
                      setPlanData({...planData, references: newRefs});
                    }} className="text-red-500 hover:bg-red-50 p-2 rounded"><Trash2 size={16}/></button>
                  </div>
                ))}
              </div>

              {/* Stages */}
              <div className="space-y-3">
                <div className="flex justify-between items-center border-b pb-2">
                  <h3 className="font-bold text-slate-700">المراحل</h3>
                  <button onClick={() => setPlanData({...planData, stages: [...(planData.stages || []), {name: '', duration: '', activities: '', evaluation: ''}]})} className="text-blue-600 hover:bg-blue-50 p-1 rounded"><Plus size={16}/></button>
                </div>
                {planData.stages?.map((stage, i) => (
                  <div key={i} className="border border-slate-200 rounded-lg p-3 space-y-3 bg-slate-50">
                    <div className="flex justify-between items-center">
                      <span className="font-bold text-sm text-slate-500">مرحلة {i + 1}</span>
                      <button onClick={() => {
                        const newStages = (planData.stages || []).filter((_, idx) => idx !== i);
                        setPlanData({...planData, stages: newStages});
                      }} className="text-red-500 hover:bg-red-100 p-1 rounded"><Trash2 size={16}/></button>
                    </div>
                    <div className="grid grid-cols-3 gap-2">
                      <input type="text" value={stage.name} onChange={e => {
                        const newStages = [...(planData.stages || [])];
                        newStages[i].name = e.target.value;
                        setPlanData({...planData, stages: newStages});
                      }} className="col-span-2 border p-2 rounded text-sm" placeholder="اسم المرحلة" />
                      <input type="text" value={stage.duration} onChange={e => {
                        const newStages = [...(planData.stages || [])];
                        newStages[i].duration = e.target.value;
                        setPlanData({...planData, stages: newStages});
                      }} className="border p-2 rounded text-sm" placeholder="المدة" />
                    </div>
                    <textarea value={stage.activities} onChange={e => {
                        const newStages = [...(planData.stages || [])];
                        newStages[i].activities = e.target.value;
                        setPlanData({...planData, stages: newStages});
                      }} className="w-full border p-2 rounded text-sm h-24 resize-none" placeholder="الوضعيات التعليمية التعلمية" />
                    <textarea value={stage.evaluation} onChange={e => {
                        const newStages = [...(planData.stages || [])];
                        newStages[i].evaluation = e.target.value;
                        setPlanData({...planData, stages: newStages});
                      }} className="w-full border p-2 rounded text-sm h-16 resize-none" placeholder="التقويم" />
                  </div>
                ))}
              </div>

            </div>
          </div>
        </div>

        {/* Preview Area */}
        <div className="flex-1 flex justify-center overflow-x-auto print:overflow-visible pb-10">
          <div className="bg-white shadow-2xl print:shadow-none print:w-full w-[210mm] min-h-[297mm] p-8 print:p-0 transition-all">
            <LessonPlanPreview data={planData} />
          </div>
        </div>

      </div>
    </div>
  );
}
