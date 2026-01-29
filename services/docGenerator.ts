
import { 
  Document, 
  Packer, 
  Paragraph, 
  TextRun, 
  Table, 
  TableRow, 
  TableCell, 
  WidthType, 
  AlignmentType, 
  BorderStyle, 
  PageOrientation, 
  HeadingLevel,
  VerticalAlign,
  Footer,
  PageNumber,
  NumberOfPages
} from 'docx';
import { CustomerInfo, ExcelData } from '../types';

/**
 * Helper to trigger a file download in the browser without external libraries
 */
const saveFile = (blob: Blob, fileName: string) => {
  const url = window.URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  window.URL.revokeObjectURL(url);
  document.body.removeChild(a);
};

export const generateAcceptanceDoc = async (customer: CustomerInfo, excelData: ExcelData) => {
  const today = new Date();
  const dateStr = `Ngày ${today.getDate()} tháng ${today.getMonth() + 1} năm ${today.getFullYear()}`;

  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            size: {
              orientation: PageOrientation.LANDSCAPE,
            },
          },
        },
        footers: {
          default: new Footer({
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({ text: "Trang ", size: 20 }),
                  new TextRun({ children: [PageNumber.CURRENT], size: 20 }),
                  new TextRun({ text: " / ", size: 20 }),
                  new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 20 }),
                ],
              }),
            ],
          }),
        },
        children: [
          // Header Table (2 columns: Company vs Motto)
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            borders: {
              top: { style: BorderStyle.NONE },
              bottom: { style: BorderStyle.NONE },
              left: { style: BorderStyle.NONE },
              right: { style: BorderStyle.NONE },
              insideHorizontal: { style: BorderStyle.NONE },
              insideVertical: { style: BorderStyle.NONE },
            },
            rows: [
              new TableRow({
                children: [
                  new TableCell({
                    width: { size: 40, type: WidthType.PERCENTAGE },
                    children: [
                      new Paragraph({
                        children: [
                          new TextRun({ text: "CÔNG TY VẠN XUÂN", bold: true, size: 24 }),
                        ],
                        alignment: AlignmentType.CENTER,
                      }),
                      new Paragraph({
                        children: [
                          new TextRun({ text: "------------------", size: 20 }),
                        ],
                        alignment: AlignmentType.CENTER,
                      }),
                    ],
                  }),
                  new TableCell({
                    width: { size: 60, type: WidthType.PERCENTAGE },
                    children: [
                      new Paragraph({
                        children: [
                          new TextRun({ text: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", bold: true, size: 24 }),
                        ],
                        alignment: AlignmentType.CENTER,
                      }),
                      new Paragraph({
                        children: [
                          new TextRun({ text: "Độc lập - Tự do - Hạnh phúc", bold: true, size: 22 }),
                        ],
                        alignment: AlignmentType.CENTER,
                      }),
                      new Paragraph({
                        children: [
                          new TextRun({ text: "-------------------------------", size: 20 }),
                        ],
                        alignment: AlignmentType.CENTER,
                      }),
                    ],
                  }),
                ],
              }),
            ],
          }),

          new Paragraph({ text: "", spacing: { before: 400, after: 400 } }),

          // Title
          new Paragraph({
            heading: HeadingLevel.HEADING_1,
            alignment: AlignmentType.CENTER,
            children: [
              new TextRun({ text: "BIÊN BẢN NGHIỆM THU TRANG THIẾT BỊ", bold: true, size: 32 }),
            ],
          }),

          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [
              new TextRun({ text: dateStr, italics: true, size: 24 }),
            ],
          }),

          new Paragraph({ text: "", spacing: { before: 200 } }),

          // Parties Info
          new Paragraph({
            children: [
              new TextRun({ text: "BÊN A: CÔNG TY VẠN XUÂN", bold: true, size: 24 }),
            ],
          }),
          new Paragraph({
            children: [
              new TextRun({ text: "- Đại diện: ", size: 24 }),
              new TextRun({ text: "Mr. Quế Nguyễn", bold: true, size: 24 }),
              new TextRun({ text: " - Chức vụ: Tech Manager", size: 24 }),
            ],
          }),
          
          new Paragraph({ text: "", spacing: { before: 100 } }),

          new Paragraph({
            children: [
              new TextRun({ text: `BÊN B: ${customer.customerName.toUpperCase()}`, bold: true, size: 24 }),
            ],
          }),
          new Paragraph({
            children: [
              new TextRun({ text: "- Đại diện: ", size: 24 }),
              new TextRun({ text: customer.representative, bold: true, size: 24 }),
            ],
          }),
          new Paragraph({
            children: [
              new TextRun({ text: `- Địa chỉ: ${customer.address}`, size: 24 }),
            ],
          }),

          new Paragraph({ text: "", spacing: { before: 200 } }),
          new Paragraph({
            children: [
              new TextRun({ text: "Hai bên cùng thống nhất nghiệm thu các trang thiết bị sau:", size: 24 }),
            ],
          }),
          new Paragraph({ text: "", spacing: { before: 200 } }),

          // Equipment Table - Removed STT injection
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              // Header Row
              new TableRow({
                tableHeader: true,
                children: excelData.headers.map(header => (
                  new TableCell({
                    children: [new Paragraph({ children: [new TextRun({ text: header, bold: true })], alignment: AlignmentType.CENTER })],
                    verticalAlign: VerticalAlign.CENTER,
                  })
                ))
              }),
              // Data Rows
              ...excelData.rows.map((row) => (
                new TableRow({
                  children: excelData.headers.map(header => (
                    new TableCell({
                      children: [new Paragraph({ text: String(row[header] ?? "") })],
                    })
                  ))
                })
              ))
            ],
          }),

          new Paragraph({ text: "", spacing: { before: 400 } }),

          // Final Statement
          new Paragraph({
            children: [
              new TextRun({ text: "Biên bản được lập thành 02 bản có giá trị pháp lý như nhau, mỗi bên giữ 01 bản.", size: 24 }),
            ],
          }),

          new Paragraph({ text: "", spacing: { before: 600 } }),

          // Signatures with names and space
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            borders: {
              top: { style: BorderStyle.NONE },
              bottom: { style: BorderStyle.NONE },
              left: { style: BorderStyle.NONE },
              right: { style: BorderStyle.NONE },
              insideHorizontal: { style: BorderStyle.NONE },
              insideVertical: { style: BorderStyle.NONE },
            },
            rows: [
              new TableRow({
                children: [
                  new TableCell({
                    width: { size: 50, type: WidthType.PERCENTAGE },
                    children: [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [new TextRun({ text: "ĐẠI DIỆN BÊN A", bold: true, size: 24 })],
                      }),
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [new TextRun({ text: "(Ký, ghi rõ họ tên)", italics: true, size: 20 })],
                      }),
                      new Paragraph({ text: "" }),
                      new Paragraph({ text: "" }),
                      new Paragraph({ text: "" }),
                      new Paragraph({ text: "" }),
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [new TextRun({ text: "Mr. Quế Nguyễn", bold: true, size: 24 })],
                      }),
                    ],
                  }),
                  new TableCell({
                    width: { size: 50, type: WidthType.PERCENTAGE },
                    children: [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [new TextRun({ text: "ĐẠI DIỆN BÊN B", bold: true, size: 24 })],
                      }),
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [new TextRun({ text: "(Ký, ghi rõ họ tên)", italics: true, size: 20 })],
                      }),
                      new Paragraph({ text: "" }),
                      new Paragraph({ text: "" }),
                      new Paragraph({ text: "" }),
                      new Paragraph({ text: "" }),
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [new TextRun({ text: customer.representative, bold: true, size: 24 })],
                      }),
                    ],
                  }),
                ],
              }),
            ],
          }),
        ],
      },
    ],
  });

  const blob = await Packer.toBlob(doc);
  const safeCustomerName = customer.customerName.replace(/[/\\?%*:|"<>]/g, '-').replace(/\s+/g, '_') || 'Khach_Hang';
  const fileName = `Bien_Ban_Nghiem_Thu_${safeCustomerName}.docx`;
  saveFile(blob, fileName);
};
