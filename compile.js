import fs from 'fs';
import path from 'path';
import pptxgen from 'pptxgenjs';
import { 
  Document, 
  Packer, 
  Paragraph, 
  TextRun, 
  Table, 
  TableRow, 
  TableCell, 
  WidthType, 
  ImageRun, 
  AlignmentType, 
  HeadingLevel,
  BorderStyle
} from 'docx';

const GRAY_PLACEHOLDER_BASE64 = 'iVBORw0KGgoAAAANS...'; // Fallback
const GRAY_PLACEHOLDER_BUFFER = Buffer.from(GRAY_PLACEHOLDER_BASE64, 'base64');

// Helper: Fetch image from URL or load local file
async function loadImageBuffer(p, safeTitle) {
  const localPath = path.resolve(`./image_${p.id}.png`);
  if (fs.existsSync(localPath)) {
    console.log(`[Local Image] Loaded image_${p.id}.png`);
    return fs.readFileSync(localPath);
  }

  if (safeTitle) {
    const subfolderPath = path.resolve(`./output/${safeTitle}/image_${p.id}.png`);
    if (fs.existsSync(subfolderPath)) {
      console.log(`[Subfolder Image] Loaded image_${p.id}.png from output/${safeTitle}`);
      return fs.readFileSync(subfolderPath);
    }
  }

  if (p.imageUrl) {
    try {
      const response = await fetch(p.imageUrl);
      if (response.ok) {
        const arrayBuffer = await response.arrayBuffer();
        return Buffer.from(arrayBuffer);
      }
    } catch (error) {
      console.warn(`[Fetch Warning] Could not fetch online image for paragraph ${p.id}`);
    }
  }
  return null;
}


async function compilePPTX(lectureData, outputPath) {
  const pptx = new pptxgen();
  pptx.layout = 'LAYOUT_16x9';
  
  const { title, paragraphs, quizzes, imageStyle } = lectureData;

  // 1. Cover Slide
  const coverSlide = pptx.addSlide();
  coverSlide.background = { color: 'F5F7FA' };
  
  coverSlide.addText(title, {
    x: 0.8, y: 1.8, w: 11.5, h: 1.5,
    fontSize: 40, bold: true, color: '1A202C', fontFace: 'Microsoft JhengHei'
  });
  coverSlide.addText('上課講義與精美簡報懶人包', {
    x: 0.8, y: 3.3, w: 8.0, h: 0.5,
    fontSize: 20, color: '4A5568', fontFace: 'Microsoft JhengHei'
  });
  coverSlide.addText(`圖片風格：${imageStyle} | 生成時間：${new Date().toLocaleDateString()}`, {
    x: 0.8, y: 5.5, w: 8.0, h: 0.5,
    fontSize: 12, color: '718096', fontFace: 'Microsoft JhengHei'
  });

  // 2. Paragraph Slides
  for (let i = 0; i < paragraphs.length; i++) {
    const p = paragraphs[i];
    const slide = pptx.addSlide();
    slide.background = { color: 'FFFFFF' };

    slide.addText(`單元內容 (${i + 1} / ${paragraphs.length})`, {
      x: 0.5, y: 0.3, w: 8.0, h: 0.4,
      fontSize: 12, color: '718096', fontFace: 'Microsoft JhengHei', bold: true
    });

    // Fetch image as buffer, convert to base64 for pptxgenjs
    const safeTitle = title.replace(/[\\\/\:\*\?\"\<\>\|]/g, '_');
    let imgBuffer = await loadImageBuffer(p, safeTitle);
    
    if (imgBuffer) {
      slide.addImage({
        data: `image/png;base64,${imgBuffer.toString('base64')}`,
        x: 0.5, y: 0.9, w: 5.2, h: 5.2,
        sizing: { type: 'contain' }
      });
    } else {
      slide.addText('[圖片載入失敗]', {
        x: 0.5, y: 3.2, w: 5.2, h: 0.5,
        align: 'center', fontSize: 14, color: 'A0AEC0', fontFace: 'Microsoft JhengHei'
      });
    }

    const textX = 6.0;
    const textW = 6.8;

    if (p.isClassical) {
      slide.addText('【原文】', {
        x: textX, y: 0.9, w: textW, h: 0.3,
        fontSize: 14, bold: true, color: '2B6CB0', fontFace: 'Microsoft JhengHei'
      });
      slide.addText(p.originalText, {
        x: textX, y: 1.25, w: textW, h: 1.8,
        fontSize: 13, color: '2D3748', fontFace: 'Microsoft JhengHei',
        fill: { color: 'F7FAFC' }, margin: [0.08, 0.08, 0.08, 0.08], valign: 'top', fit: 'shrink'
      });
      slide.addText('【白話譯文】', {
        x: textX, y: 3.15, w: textW, h: 0.3,
        fontSize: 14, bold: true, color: 'C05621', fontFace: 'Microsoft JhengHei'
      });
      slide.addText(p.translatedText, {
        x: textX, y: 3.5, w: textW, h: 1.8,
        fontSize: 13, color: '2D3748', fontFace: 'Microsoft JhengHei',
        fill: { color: 'FFFDF5' }, margin: [0.08, 0.08, 0.08, 0.08], valign: 'top', fit: 'shrink'
      });
      slide.addText(`重點筆記：${p.simplifiedText}`, {
        x: textX, y: 5.4, w: textW, h: 0.8,
        fontSize: 11, color: '4A5568', italic: true, fontFace: 'Microsoft JhengHei', bullet: true
      });
    } else {
      slide.addText('【講義段落釋義】', {
        x: textX, y: 0.9, w: textW, h: 0.4,
        fontSize: 16, bold: true, color: '2B6CB0', fontFace: 'Microsoft JhengHei'
      });
      slide.addText(p.originalText, {
        x: textX, y: 1.4, w: textW, h: 2.2,
        fontSize: 14, color: '2D3748', fontFace: 'Microsoft JhengHei', valign: 'top', autoFit: true
      });
      slide.addText('【核心摘要】', {
        x: textX, y: 3.7, w: textW, h: 0.3,
        fontSize: 14, bold: true, color: '2F855A', fontFace: 'Microsoft JhengHei'
      });
      slide.addText(p.simplifiedText, {
        x: textX, y: 4.05, w: textW, h: 2.0,
        fontSize: 13, color: '2D3748', fontFace: 'Microsoft JhengHei',
        fill: { color: 'F0FFF4' }, margin: [0.08, 0.08, 0.08, 0.08], valign: 'top', fit: 'shrink'
      });
    }
  }

  // 3. Quiz Slides
  for (let j = 0; j < quizzes.length; j++) {
    const q = quizzes[j];
    const slide = pptx.addSlide();
    slide.background = { color: 'F7FAFC' };

    slide.addText(`隨堂學習評量 (${j + 1} / ${quizzes.length})`, {
      x: 0.5, y: 0.4, w: 8.0, h: 0.4,
      fontSize: 14, color: '4A5568', fontFace: 'Microsoft JhengHei', bold: true
    });

    slide.addText(`${j + 1}. ${q.question}`, {
      x: 0.5, y: 0.9, w: 12.0, h: 1.2,
      fontSize: 20, bold: true, color: '1A202C', fontFace: 'Microsoft JhengHei', valign: 'middle'
    });

    if (q.options && q.options.length > 0) {
      const col1X = 0.8;
      const col2X = 6.8;
      const optionW = 5.6;
      
      const optionStyle = {
        fontSize: 16, color: '2D3748', fontFace: 'Microsoft JhengHei',
        fill: { color: 'FFFFFF' },
        line: { color: 'E2E8F0', width: 1 },
        margin: [0.1, 0.1, 0.1, 0.1], valign: 'middle'
      };

      slide.addText(q.options[0], { ...optionStyle, x: col1X, y: 2.3, w: optionW, h: 0.8 });
      if (q.options[1]) slide.addText(q.options[1], { ...optionStyle, x: col1X, y: 3.3, w: optionW, h: 0.8 });
      if (q.options[2]) slide.addText(q.options[2], { ...optionStyle, x: col2X, y: 2.3, w: optionW, h: 0.8 });
      if (q.options[3]) slide.addText(q.options[3], { ...optionStyle, x: col2X, y: 3.3, w: optionW, h: 0.8 });

      slide.addText(`正確答案：${q.answer} \n解析：${q.explanation}`, {
        x: 0.8, y: 4.9, w: 11.6, h: 1.2,
        fontSize: 13, color: '2C5282', fontFace: 'Microsoft JhengHei',
        fill: { color: 'EBF8FF' }, margin: [0.08, 0.08, 0.08, 0.08], valign: 'top', fit: 'shrink'
      });
    } else {
      slide.addText('（請引導學生發表想法或記錄筆記）', {
        x: 0.8, y: 2.7, w: 11.6, h: 2.0,
        fontSize: 16, color: '718096', fontFace: 'Microsoft JhengHei',
        fill: { color: 'FFFFFF' },
        line: { color: 'CBD5E0', width: 1, dashType: 'dash' },
        margin: [0.15, 0.15, 0.15, 0.15], valign: 'middle', align: 'center'
      });
      slide.addText(`引導解析：${q.explanation}`, {
        x: 0.8, y: 4.9, w: 11.6, h: 1.2,
        fontSize: 13, color: '2F855A', fontFace: 'Microsoft JhengHei',
        fill: { color: 'F0FFF4' }, margin: [0.08, 0.08, 0.08, 0.08], valign: 'top', fit: 'shrink'
      });
    }
  }

  // 4. Thank You Slide
  const endSlide = pptx.addSlide();
  endSlide.background = { color: '1A202C' };
  endSlide.addText('學習完成！', {
    x: 0.5, y: 2.2, w: 12.0, h: 1.0,
    fontSize: 44, bold: true, color: 'FFFFFF', align: 'center', fontFace: 'Microsoft JhengHei'
  });

  await pptx.writeFile({ fileName: outputPath });
}

async function compileWord(lectureData, outputPath) {
  const { title, paragraphs, quizzes, imageStyle } = lectureData;
  const safeTitle = title.replace(/[\\\/\:\*\?\"\<\>\|]/g, '_');
  const contentChildren = [
    new Paragraph({
      text: title,
      heading: HeadingLevel.TITLE,
      alignment: AlignmentType.CENTER,
      spacing: { before: 200, after: 100 }
    }),
    new Paragraph({
      text: '國文科上課講義與課後評量學習單',
      alignment: AlignmentType.CENTER,
      spacing: { after: 300 }
    }),
    new Paragraph({
      children: [
        new TextRun({ text: `圖片藝術風格：${imageStyle}`, color: '4A5568', size: 20 }),
        new TextRun({ text: '  |  ' }),
        new TextRun({ text: `生成時間：${new Date().toLocaleDateString()}`, color: '4A5568', size: 20 })
      ],
      alignment: AlignmentType.CENTER,
      spacing: { after: 600 }
    })
  ];

  // Add paragraphs and images
  for (let i = 0; i < paragraphs.length; i++) {
    const p = paragraphs[i];
    
    // Page break for every paragraph except the first one
    if (i > 0) {
      contentChildren.push(
        new Paragraph({
          text: '',
          pageBreakBefore: true
        })
      );
    }

    contentChildren.push(
      new Paragraph({
        text: `第一部分：講義單元 ${i + 1}`,
        heading: HeadingLevel.HEADING_2,
        spacing: { before: 400, after: 200 }
      })
    );

    if (p.isClassical) {
      const tableRow = new TableRow({
        children: [
          new TableCell({
            width: { size: 50, type: WidthType.PERCENTAGE },
            margins: { top: 150, bottom: 150, left: 150, right: 150 },
            shading: { fill: 'F7FAFC' },
            children: [
              new Paragraph({
                children: [new TextRun({ text: '【原文】', bold: true, color: '2B6CB0', size: 22 })],
                spacing: { after: 100 }
              }),
              ...p.originalText.split('\n').map(line => new Paragraph({
                children: [new TextRun({ text: line, size: 22, color: '2D3748' })],
                spacing: { after: 50 }
              }))
            ]
          }),
          new TableCell({
            width: { size: 50, type: WidthType.PERCENTAGE },
            margins: { top: 150, bottom: 150, left: 150, right: 150 },
            shading: { fill: 'FFFDF5' },
            children: [
              new Paragraph({
                children: [new TextRun({ text: '【白話譯文】', bold: true, color: 'C05621', size: 22 })],
                spacing: { after: 100 }
              }),
              ...p.translatedText.split('\n').map(line => new Paragraph({
                children: [new TextRun({ text: line, size: 22, color: '2D3748' })],
                spacing: { after: 50 }
              }))
            ]
          })
        ]
      });

      contentChildren.push(
        new Table({
          width: { size: 100, type: WidthType.PERCENTAGE },
          rows: [tableRow],
          spacing: { after: 200 }
        })
      );
    } else {
      contentChildren.push(
        new Paragraph({
          children: [new TextRun({ text: '【文章內容】', bold: true, color: '2B6CB0', size: 22 })],
          spacing: { after: 100 }
        }),
        new Paragraph({
          children: [new TextRun({ text: p.originalText, size: 24, color: '2D3748' })],
          spacing: { after: 200 }
        })
      );
    }

    contentChildren.push(
      new Paragraph({
        children: [new TextRun({ text: '【核心大意與重點整理】', bold: true, color: '2F855A', size: 22 })],
        spacing: { before: 100, after: 100 }
      }),
      new Paragraph({
        children: [new TextRun({ text: p.simplifiedText, size: 22, color: '2D3748' })],
        spacing: { after: 200 }
      })
    );

    // Fetch or load local image as buffer for word
    let imageBuf = await loadImageBuffer(p, safeTitle);

    if (imageBuf) {
      contentChildren.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            new ImageRun({
              type: "png",
              data: imageBuf,
              transformation: { width: 380, height: 380 }
            })
          ],
          spacing: { before: 150, after: 100 }
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            new TextRun({ text: `圖 ${i + 1}：情境示意圖（風格：${imageStyle}）`, size: 18, italic: true, color: '718096' })
          ],
          spacing: { after: 300 }
        })
      );
    }
  }

  // Quizzes page
  contentChildren.push(new Paragraph({ text: '', pageBreakBefore: true }));

  contentChildren.push(
    new Paragraph({
      text: '第二部分：適時學習評量',
      heading: HeadingLevel.HEADING_2,
      spacing: { before: 300, after: 200 }
    }),
    new Paragraph({
      children: [new TextRun({ text: '請閱讀上方文章與重點摘要，回答下列問題以自我檢測學習成效。', size: 22, italic: true })],
      spacing: { after: 300 }
    })
  );

  for (let j = 0; j < quizzes.length; j++) {
    const q = quizzes[j];
    
    contentChildren.push(
      new Paragraph({
        children: [
          new TextRun({ text: `問題 ${j + 1}：`, bold: true, size: 24, color: '1A202C' }),
          new TextRun({ text: q.question, size: 24, color: '1A202C' })
        ],
        spacing: { before: 200, after: 100 }
      })
    );

    if (q.options && q.options.length > 0) {
      q.options.forEach(opt => {
        contentChildren.push(
          new Paragraph({
            children: [new TextRun({ text: `□  ${opt}`, size: 22, color: '4A5568' })],
            spacing: { left: 360, after: 80 }
          })
        );
      });

      contentChildren.push(
        new Paragraph({
          children: [new TextRun({ text: '--------------------------------------------------', color: 'CBD5E0' })],
          spacing: { before: 100, after: 50 }
        }),
        new Paragraph({
          children: [
            new TextRun({ text: `【解析解答】正確答案為 (${q.answer})。`, bold: true, color: '2B6CB0', size: 20 }),
            new TextRun({ text: ` 解析：${q.explanation}`, color: '2D3748', size: 20 })
          ],
          spacing: { after: 300 }
        })
      );
    } else {
      contentChildren.push(
        new Paragraph({
          children: [
            new TextRun({ text: '答題欄：\n', size: 22, color: 'A0AEC0' }),
            new TextRun({ text: '_____________________________________________________________________\n', color: 'CBD5E0' }),
            new TextRun({ text: '_____________________________________________________________________', color: 'CBD5E0' })
          ],
          spacing: { left: 200, before: 100, after: 200 }
        }),
        new Paragraph({
          children: [new TextRun({ text: '--------------------------------------------------', color: 'CBD5E0' })],
          spacing: { before: 100, after: 50 }
        }),
        new Paragraph({
          children: [
            new TextRun({ text: '【引導提示與詳解】', bold: true, color: '2F855A', size: 20 }),
            new TextRun({ text: q.explanation, color: '2D3748', size: 20 })
          ],
          spacing: { after: 300 }
        })
      );
    }
  }

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: {
            font: {
              ascii: "Times New Roman",
              eastAsia: "DFKai-SB"
            }
          }
        }
      }
    },
    sections: [{
      properties: {
        page: {
          margin: {
            top: 720,
            bottom: 720,
            left: 720,
            right: 720
          }
        }
      },
      children: contentChildren
    }]
  });

  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync(outputPath, buffer);
}

async function main() {
  const jsonPath = path.resolve('./data.json');
  if (!fs.existsSync(jsonPath)) {
    console.error('Missing data.json');
    process.exit(1);
  }

  const lectureData = JSON.parse(fs.readFileSync(jsonPath, 'utf-8'));
  const safeTitle = lectureData.title.replace(/[\\\/\:\*\?\"\<\>\|]/g, '_');
  
  // Create a lesson-specific subfolder in output directory
  const outputDir = path.resolve(`./output/${safeTitle}`);
  if (!fs.existsSync(outputDir)) {
    fs.mkdirSync(outputDir, { recursive: true });
  }
  
  const pptxPath = path.join(outputDir, `${safeTitle}_上課簡報.pptx`);
  const docxPath = path.join(outputDir, `${safeTitle}_教學講義.docx`);

  console.log(`Target Output Folder: ${outputDir}`);
  console.log('Compiling PowerPoint presentation...');
  await compilePPTX(lectureData, pptxPath);
  console.log(`Saved PPTX to ${pptxPath}`);

  console.log('Compiling Word document...');
  await compileWord(lectureData, docxPath);
  console.log(`Saved DOCX to ${docxPath}`);

  console.log('Done!');
}

main().catch(err => {
  console.error('Compilation failed:', err);
  process.exit(1);
});
