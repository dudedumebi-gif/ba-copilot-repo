# Document Generation Guide

This guide explains how to implement document generation functionality for the BA Chatbot Assistant, enabling users to download Business Case Summaries, stakeholder communications, and risk assessments as Word documents or PDFs.

## Overview

The chatbot can generate structured content that users may want to export as downloadable documents. This guide covers two approaches:

1. **Client-side Word Document Generation** using the `docx` library
2. **Server-side PDF Compilation** using libraries like `pdfkit` or `jspdf`

## Option 1: Client-side Word Document Generation (Recommended)

### Prerequisites

The `docx` package is already installed in this project.

### Implementation Steps

#### 1. Create a Document Generation Utility

Create `lib/doc-generator.ts`:

```typescript
import { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType } from 'docx';

export interface DocumentSection {
  title: string;
  content: string;
  level?: HeadingLevel;
}

export interface DocumentData {
  title: string;
  sections: DocumentSection[];
  metadata?: {
    author?: string;
    date?: string;
    version?: string;
  };
}

export async function generateWordDocument(data: DocumentData): Promise<Blob> {
  const children: Paragraph[] = [];

  // Add title
  children.push(
    new Paragraph({
      text: data.title,
      heading: HeadingLevel.HEADING_1,
      alignment: AlignmentType.CENTER,
      spacing: { after: 400 },
    })
  );

  // Add metadata if provided
  if (data.metadata) {
    if (data.metadata.date) {
      children.push(
        new Paragraph({
          children: [
            new TextRun({
              text: `Date: ${data.metadata.date}`,
              italics: true,
            }),
          ],
          alignment: AlignmentType.RIGHT,
          spacing: { after: 200 },
        })
      );
    }
    if (data.metadata.author) {
      children.push(
        new Paragraph({
          children: [
            new TextRun({
              text: `Author: ${data.metadata.author}`,
              italics: true,
            }),
          ],
          alignment: AlignmentType.RIGHT,
          spacing: { after: 400 },
        })
      );
    }
  }

  // Add sections
  data.sections.forEach((section) => {
    children.push(
      new Paragraph({
        text: section.title,
        heading: section.level || HeadingLevel.HEADING_2,
        spacing: { before: 400, after: 200 },
      })
    );

    // Split content into paragraphs
    const paragraphs = section.content.split('\n\n');
    paragraphs.forEach((para) => {
      if (para.trim()) {
        children.push(
          new Paragraph({
            children: [
              new TextRun({
                text: para,
                size: 24, // 12pt
              }),
            ],
            spacing: { after: 200 },
          })
        );
      }
    });
  });

  const doc = new Document({
    sections: [
      {
        properties: {},
        children,
      },
    ],
  });

  return await Packer.toBlob(doc);
}

export function downloadDocument(blob: Blob, filename: string) {
  const url = window.URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  window.URL.revokeObjectURL(url);
}
```

#### 2. Integrate with Chat Interface

Update `app/page.tsx` to add a download button:

```typescript
import { generateWordDocument, downloadDocument, DocumentData } from '@/lib/doc-generator';

// Add this function to your component
const handleDownloadDocument = async () => {
  const documentData: DocumentData = {
    title: 'Business Case Summary',
    metadata: {
      date: new Date().toLocaleDateString(),
      version: '1.0',
    },
    sections: messages
      .filter(msg => msg.role === 'assistant')
      .map((msg, idx) => ({
        title: `Section ${idx + 1}`,
        content: msg.content,
        level: HeadingLevel.HEADING_2,
      })),
  };

  try {
    const blob = await generateWordDocument(documentData);
    downloadDocument(blob, 'business-case-summary.docx');
  } catch (error) {
    console.error('Failed to generate document:', error);
  }
};

// Add download button in the UI
<button
  onClick={handleDownloadDocument}
  className="px-3 py-1.5 text-xs font-medium bg-purple-50 text-purple-700 rounded-full hover:bg-purple-100 transition-colors"
>
  Download as Word
</button>
```

#### 3. Parse Chat Responses for Structured Data

Enhance the API response to include structured data:

```typescript
// In app/api/chat/route.ts
interface StructuredResponse {
  message: string;
  documentData?: DocumentData;
}

// Update the generateLLMResponse function to return structured data
async function generateLLMResponse(messages: Message[]): Promise<StructuredResponse> {
  const lastMessage = messages[messages.length - 1];
  const userContent = lastMessage.content;

  if (userContent.includes('/generate-doc')) {
    return {
      message: 'Business Case Summary generated successfully.',
      documentData: {
        title: 'Business Case Summary',
        sections: [
          {
            title: 'Executive Summary',
            content: 'This document outlines the business case for...',
          },
          {
            title: 'Objectives',
            content: 'The primary objectives are...',
          },
          // Add more sections as needed
        ],
      },
    };
  }

  return { message: 'Response message...' };
}
```

## Option 2: Server-side PDF Compilation

### Prerequisites

Install PDF generation library:

```bash
npm install pdfkit jspdf
npm install --save-dev @types/pdfkit
```

### Implementation Steps

#### 1. Create PDF Generation API Route

Create `app/api/generate-pdf/route.ts`:

```typescript
import { NextRequest, NextResponse } from 'next/server';
import PDFDocument from 'pdfkit';

export async function POST(request: NextRequest) {
  try {
    const { title, sections } = await request.json();

    const doc = new PDFDocument();
    const chunks: Buffer[] = [];

    doc.on('data', (chunk) => chunks.push(chunk));
    doc.on('end', () => {
      const pdfBuffer = Buffer.concat(chunks);
      return new NextResponse(pdfBuffer, {
        headers: {
          'Content-Type': 'application/pdf',
          'Content-Disposition': `attachment; filename="${title}.pdf"`,
        },
      });
    });

    // Add title
    doc.fontSize(20).text(title, { align: 'center' });
    doc.moveDown();

    // Add sections
    sections.forEach((section: any) => {
      doc.fontSize(14).text(section.title);
      doc.fontSize(12).text(section.content);
      doc.moveDown();
    });

    doc.end();

    return new NextResponse(chunks, {
      headers: {
        'Content-Type': 'application/pdf',
        'Content-Disposition': `attachment; filename="${title}.pdf"`,
      },
    });
  } catch (error) {
    console.error('PDF generation error:', error);
    return NextResponse.json(
      { error: 'Failed to generate PDF' },
      { status: 500 }
    );
  }
}
```

#### 2. Call PDF API from Frontend

```typescript
const handleDownloadPDF = async () => {
  const response = await fetch('/api/generate-pdf', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      title: 'Business Case Summary',
      sections: messages
        .filter(msg => msg.role === 'assistant')
        .map((msg, idx) => ({
          title: `Section ${idx + 1}`,
          content: msg.content,
        })),
    }),
  });

  if (response.ok) {
    const blob = await response.blob();
    downloadDocument(blob, 'business-case-summary.pdf');
  }
};
```

## Best Practices

1. **Error Handling**: Always wrap document generation in try-catch blocks
2. **User Feedback**: Show loading states during document generation
3. **File Naming**: Use descriptive filenames with timestamps
4. **Content Validation**: Ensure content is properly formatted before generation
5. **Performance**: For large documents, consider server-side generation to avoid browser timeouts

## Testing Document Generation

1. Start the development server: `npm run dev`
2. Navigate to the chat interface
3. Use the `/generate-doc` command
4. Click the download button
5. Verify the document opens correctly in Word/PDF viewer

## Environment Variables

No additional environment variables are required for document generation. The functionality works entirely with the installed packages.

## Next Steps

- Integrate with actual LLM responses to parse structured data
- Add document templates for different document types
- Implement versioning for generated documents
- Add document preview functionality before download
