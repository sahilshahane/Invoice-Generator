"use client";

import React, { useState, useEffect, useRef, ChangeEvent } from 'react';
import { 
  Document, 
  Packer, 
  Paragraph, 
  TextRun, 
  Table, 
  TableRow, 
  TableCell, 
  WidthType, 
  BorderStyle,
  AlignmentType,
  ImageRun
} from 'docx';
import { saveAs } from 'file-saver';
import { renderAsync } from 'docx-preview';
import { numberToWordsINR } from 'number-to-words-inr'

interface InvoiceData {
  invoiceNo: string;
  date: string;
  startDate: string;
  endDate: string;
  billingDays: string;
  agreementDate: string;
  perDayAmount: string;
  overrideAmount: string;
  role: string;
  recipientCompany: string;
  recipientAddressLine1: string;
  recipientAddressLine2: string;
  recipientCityPin: string;
  recipientName: string;
  bankName: string;
  accountNumber: string;
  ifsc: string;
  branch: string;
  accountHolderName: string;
  signature: string | null;
  signatureType?: 'png' | 'jpg';
  sigWidth?: number;
  sigHeight?: number;
}

const DynamicInvoiceGenerator = () => {
  const previewContainerRef = useRef<HTMLDivElement>(null);
  const documentBlobRef = useRef<Blob | null>(null);

  const getTodayInputFormat = () => {
    const today = new Date();
    const day = String(today.getDate()).padStart(2, '0');
    const month = String(today.getMonth() + 1).padStart(2, '0');
    const year = today.getFullYear();
    return `${year}-${month}-${day}`;
  };

  const getFirstDayOfMonth = (dateString: string) => {
    const baseDate = new Date(dateString);
    const year = baseDate.getFullYear();
    const month = String(baseDate.getMonth() + 1).padStart(2, '0');
    return `${year}-${month}-01`;
  };

  const getLastDayOfMonth = (dateString: string) => {
    const baseDate = new Date(dateString);
    const lastDayObj = new Date(baseDate.getFullYear(), baseDate.getMonth() + 1, 0);
    const year = lastDayObj.getFullYear();
    const month = String(lastDayObj.getMonth() + 1).padStart(2, '0');
    const day = String(lastDayObj.getDate()).padStart(2, '0');
    return `${year}-${month}-${day}`;
  };

  const getFinancialYearString = (dateString: string) => {
    if (!dateString) return '2026-27';
    const dateObj = new Date(dateString);
    if (isNaN(dateObj.getTime())) return '2026-27';
    const year = dateObj.getFullYear();
    const month = dateObj.getMonth();
    if (month >= 3) {
      const nextYearShort = String(year + 1).slice(-2);
      return `${year}-${nextYearShort}`;
    } else {
      const currentYearShort = String(year).slice(-2);
      return `${year - 1}-${currentYearShort}`;
    }
  };

  const computeTargetInvoiceNo = (dateStr: string) => {
    const financialYear = getFinancialYearString(dateStr);
    return `AAC/${financialYear}/IN002`;
  };

  const formatInvoiceDateForDoc = (dateString: string) => {
    if (!dateString) return '';
    const dateObj = new Date(dateString);
    if (isNaN(dateObj.getTime())) return dateString;
    const day = String(dateObj.getDate()).padStart(2, '0');
    const month = String(dateObj.getMonth() + 1).padStart(2, '0');
    const year = dateObj.getFullYear();
    return `${day}-${month}-${year}`;
  };

  const formatPeriodDateForDoc = (dateString: string) => {
    if (!dateString) return '';
    const dateObj = new Date(dateString);
    if (isNaN(dateObj.getTime())) return dateString;
    const day = String(dateObj.getDate()).padStart(2, '0');
    const monthFormatter = new Intl.DateTimeFormat('en-US', { month: 'long' });
    const month = monthFormatter.format(dateObj);
    const year = dateObj.getFullYear();
    return `${day} ${month} ${year}`;
  };

  const calculateDaysBetween = (start: string, end: string) => {
    if (!start || !end) return 0;
    const sDate = new Date(start);
    const eDate = new Date(end);
    const diffTime = Math.abs(eDate.getTime() - sDate.getTime());
    const diffDays = Math.ceil(diffTime / (1000 * 60 * 60 * 24)) + 1;
    return isNaN(diffDays) ? 0 : diffDays;
  };

  const formatToWords = (num: number | string) => {
    console.log(numberToWordsINR(Number(num)).replaceAll('-', ' ').replaceAll(',', ''))
    return numberToWordsINR(Number(num)).replaceAll('-', ' ').replaceAll(',', '').replaceAll(' and ', ' ').split(' ').map(s => s[0].toUpperCase() + s.substring(1)).join(" ")
  }

  const initialDate = getTodayInputFormat();

  const [invoiceData, setInvoiceData] = useState<InvoiceData>({
    invoiceNo: computeTargetInvoiceNo(initialDate), 
    date: initialDate, 
    startDate: getFirstDayOfMonth(initialDate),
    endDate: getLastDayOfMonth(initialDate),
    billingDays: '', 
    agreementDate: '2026-03-16', 
    perDayAmount: '517.24',  
    overrideAmount: '', 
    role: 'Sr. Technician Consultancy', 
    recipientCompany: 'SCOPE T&M Pvt. Ltd.',
    recipientAddressLine1: 'EL 31/11, J Block',
    recipientAddressLine2: 'MIDC Bhosari',
    recipientCityPin: 'Pune 411026',
    recipientName: 'Mr. Rajaram Mehetre',
    bankName: 'SBI',
    accountNumber: '1234567890',
    ifsc: 'SBIN0014730',
    branch: 'Deccan Gymkhana', 
    accountHolderName: 'Pravin Namdeo Shahane',
    signature: null
  });

  const handleInputChange = (e: ChangeEvent<HTMLInputElement>) => {
    const { name, value } = e.target;
    setInvoiceData(prev => {
      const updatedState = { ...prev, [name]: value };
      if (name === 'date') {
        updatedState.invoiceNo = computeTargetInvoiceNo(updatedState.date);
        updatedState.startDate = getFirstDayOfMonth(updatedState.date);
        updatedState.endDate = getLastDayOfMonth(updatedState.date);
      }
      return updatedState;
    });
  };

  const handleFileChange = (e: ChangeEvent<HTMLInputElement>) => {
  const file = e.target.files?.[0];
  if (file) {
    const reader = new FileReader();
    reader.onload = (event) => {
      const result = event.target?.result as string;
      
      // Extract MIME type, e.g., 'jpeg' or 'png'
      let mimeType = result.split(';')[0].split('/')[1]; 
      
      // Normalization: Replace 'jpeg' with 'jpg'
      if (mimeType === 'jpeg') {
        mimeType = 'jpg';
      }

      const img = new Image();
      img.onload = () => {
        setInvoiceData(prev => ({ 
          ...prev, 
          signature: result,
          signatureType: mimeType as 'png' | 'jpg',
          sigWidth: img.width,
          sigHeight: img.height
        }));
      };
      img.src = result;
    };
    reader.readAsDataURL(file);
  }
};

 useEffect(() => {
    const savedData = localStorage.getItem('invoiceData');
    if (savedData) {
      const parsedData = JSON.parse(savedData);
      setInvoiceData(prev => ({ ...prev, ...parsedData }));
    }
  }, []);

  useEffect(() => {
    // 1. Destructure only the properties you want to persist
    const { 
      date, 
      startDate, 
      endDate, 
      billingDays, 
      overrideAmount, 
      invoiceNo, 
      ...dataToSave 
    } = invoiceData;

    // 2. Save the sanitized object
    localStorage.setItem('invoiceData', JSON.stringify(dataToSave));

    // 3. Existing document generation logic
    const doc = buildInvoiceDocument(invoiceData);
    Packer.toBlob(doc).then((blob) => {
      documentBlobRef.current = blob;
      if (previewContainerRef.current) {
        previewContainerRef.current.innerHTML = '';
        renderAsync(blob, previewContainerRef.current).catch(console.error);
      }
    });
  }, [invoiceData]);

  
  const buildInvoiceDocument = (data: InvoiceData) => {
    const calculatedDays = calculateDaysBetween(data.startDate, data.endDate);
    const billingDaysVal = data.billingDays && data.billingDays.trim() !== "" ? data.billingDays : calculatedDays;
    const numericDays = parseFloat(String(billingDaysVal)) || 0;

    const formattedStart = formatPeriodDateForDoc(data.startDate);
    const formattedEnd = formatPeriodDateForDoc(data.endDate);
    const formattedInvoiceDate = formatInvoiceDateForDoc(data.date);
    const formattedAgreementDate = formatPeriodDateForDoc(data.agreementDate);
    
    let calculatedTotal = 0;
    if (data.overrideAmount && data.overrideAmount.trim() !== "") {
      calculatedTotal = Math.abs(parseFloat(data.overrideAmount)) || 0;
    } else {
      const numericPerDay = Math.abs(parseFloat(String(data.perDayAmount).replace(/,/g, ''))) || 0;
      calculatedTotal = numericPerDay * numericDays;
    }

    const displayTotal = calculatedTotal.toLocaleString('en-IN', { maximumFractionDigits: 2 });
    const daysText = (data.billingDays && data.billingDays.trim() !== "") ? data.billingDays : numericDays;
    const dynamicDescription = `${data.role} fees for the period ${formattedStart} to ${formattedEnd} (for ${daysText} days working as per attached sheet)`;

    const documentChildren = [
      new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "Invoice", size: 28, color: "000000", underline: {} })], spacing: { after: 300 } }),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [4680, 4680],
        borders: { top: { style: BorderStyle.NONE, size: 0 }, bottom: { style: BorderStyle.NONE, size: 0 }, left: { style: BorderStyle.NONE, size: 0 }, right: { style: BorderStyle.NONE, size: 0 }, insideHorizontal: { style: BorderStyle.NONE, size: 0 }, insideVertical: { style: BorderStyle.NONE, size: 0 } },
        rows: [new TableRow({ children: [
            new TableCell({ margins: { top: 0, bottom: 0, left: 0, right: 0 }, children: [new Paragraph({ children: [new TextRun({ text: `INV. No: ${data.invoiceNo}`, bold: true, size: 22 })] })] }),
            new TableCell({ margins: { top: 0, bottom: 0, left: 0, right: 0 }, children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: `Date: ${formattedInvoiceDate}`, bold: true, size: 22 })] })] }),
        ]})],
      }),
      new Paragraph({ text: "", spacing: { after: 400 } }),
      new Paragraph({ children: [new TextRun({ text: "To,", size: 22 })] }),
      new Paragraph({
  spacing: { line: 240, after: 0 }, // 'line' controls the line height
  children: [new TextRun({ text: data.recipientCompany, size: 22 })]
}),
new Paragraph({
  spacing: { line: 240, after: 0 },
  children: [new TextRun({ text: data.recipientAddressLine1, size: 22 })]
}),
new Paragraph({
  spacing: { line: 240, after: 0 },
  children: [new TextRun({ text: data.recipientAddressLine2, size: 22 })]
}),
new Paragraph({
  spacing: { line: 240, after: 0 },
  children: [new TextRun({ text: data.recipientCityPin, size: 22 })]
}),
      new Paragraph({ children: [new TextRun({ text: `Kind Attention: ${data.recipientName}`, bold: true, size: 22 })], spacing: { before: 200, after: 300 } }),
      new Paragraph({ children: [new TextRun({ text: "Dear Sir,", size: 22 })], spacing: { after: 200 } }),
      new Paragraph({ children: [new TextRun({ text: `This is in reference to the ${data.role} agreement made with ${data.recipientCompany} Dtd ${formattedAgreementDate}.`, size: 22 })] }),
      new Paragraph({ text: "", spacing: { after: 100 } }),
      new Paragraph({ children: [new TextRun({ text: "Please find the details for the same:", size: 22 })], spacing: { after: 300 } }),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [7000, 2360],
        rows: [
          new TableRow({ tableHeader: true, children: [
              new TableCell({ margins: { top: 120, bottom: 120, left: 150, right: 150 }, children: [new Paragraph({ children: [new TextRun({ text: "Description", bold: true, size: 22 })] })] }),
              new TableCell({ margins: { top: 120, bottom: 120, left: 150, right: 150 }, children: [new Paragraph({ children: [new TextRun({ text: "Amount", bold: true, size: 22 })] })] }),
          ]}),
          new TableRow({ children: [
              new TableCell({ margins: { top: 120, bottom: 120, left: 150, right: 150 }, children: [new Paragraph({ children: [new TextRun({ text: dynamicDescription, size: 22 })] })] }),
              new TableCell({ margins: { top: 120, bottom: 120, left: 150, right: 150 }, children: [new Paragraph({ children: [new TextRun({ text: `Rs. ${displayTotal} /-`, size: 22 })] })] }),
          ]}),
          new TableRow({ children: [
              new TableCell({ margins: { top: 120, bottom: 120, left: 150, right: 150 }, children: [new Paragraph({ children: [new TextRun({ text: "Total", bold: true, size: 22 })], alignment: AlignmentType.RIGHT })] }),
              new TableCell({ margins: { top: 120, bottom: 120, left: 150, right: 150 }, children: [new Paragraph({ children: [new TextRun({ text: `Rs. ${displayTotal} /-`, bold: true, size: 22 })] })] }),
          ]}),
        ],
      }),
      new Paragraph({ children: [new TextRun({ text: `Total: ${formatToWords(Math.trunc(calculatedTotal))} Rupees ${formatToWords(calculatedTotal.toString().split('.')?.[1] || 0)} Paise`, size: 22, bold: true })], spacing: { before: 200, after: 200 } }),
      new Paragraph({ children: [new TextRun({ text: "Please transfer online or draw the cheque, favouring transfer online.", size: 22 })], spacing: { before: 200, after: 200 } }),
      new Paragraph({ children: [new TextRun({ text: `Name: Mr. ${data.accountHolderName}`, size: 22 })] }),
      new Paragraph({ children: [new TextRun({ text: `Account number: ${data.accountNumber}`, size: 22 })] }),
      new Paragraph({ children: [new TextRun({ text: `IFSC: ${data.ifsc}`, size: 22 })] }),
      new Paragraph({ children: [new TextRun({ text: `Bank name: ${data.bankName}`, size: 22 })] }),
      new Paragraph({ children: [new TextRun({ text: `Branch: ${data.branch}`, size: 22 })], spacing: { after: 200 } }),
    ];

    documentChildren.push(    
      new Paragraph({ children: [new TextRun({ text: "Thank you", size: 22 })] }),
      new Paragraph({
  children: [new TextRun({ text: "" })], // Empty text
  spacing: { after: 200 }, // Adds visual space
}), 
    );

    
    if (data.signature && data.signatureType && data.sigWidth && data.sigHeight) {
  const targetWidth = 150;
  const aspectRatio = data.sigHeight / data.sigWidth;
  const targetHeight = targetWidth * aspectRatio;

  documentChildren.push(
    new Paragraph({
      children: [
        new ImageRun({
          data: data.signature,
          transformation: { 
            width: targetWidth, 
            height: targetHeight 
          },
          type: data.signatureType
        }),
      ],
      spacing: { before: 200, after: 100 },
    })
  );
}

    documentChildren.push(
        new Paragraph({ children: [new TextRun({ text: data.accountHolderName, bold: true, size: 22 })] }),
      );

    return new Document({ 
      styles: {
        default: {
          document: {
            run: {
              font: "Arial",
            },
          },
        },
      },
      sections: [{ children: documentChildren, properties: {
      page: {
        margin: {
          left: 720,  // 0.5 inches
          right: 720, // 0.5 inches
          top: 1440,  // 1 inch
          bottom: 1440 // 1 inch
        }
      }
    }, }] });
  };

  useEffect(() => {
    const doc = buildInvoiceDocument(invoiceData);
    Packer.toBlob(doc).then((blob) => {
      documentBlobRef.current = blob;
      if (previewContainerRef.current) {
        previewContainerRef.current.innerHTML = '';
        renderAsync(blob, previewContainerRef.current).catch(console.error);
      }
    });
  }, [invoiceData]);

  const handleDownload = () => {
    if (documentBlobRef.current) {
      const cleanInvName = String(invoiceData.invoiceNo).replace(/\//g, '_');
      saveAs(documentBlobRef.current, `Invoice_${cleanInvName}.docx`);
    }
  };

  return (
    <div style={{ display: 'flex', gap: '30px', padding: '20px', fontFamily: 'sans-serif' }}>
      <div style={{ width: '350px', display: 'flex', flexDirection: 'column', gap: '8px' }}>
        <h3>Edit Invoice Fields</h3>
        <label>Invoice Date:</label>
        <input type="date" name="date" value={invoiceData.date} onChange={handleInputChange} style={inputStyle} />
        <label>Invoice Number:</label>
        <input name="invoiceNo" value={invoiceData.invoiceNo} onChange={handleInputChange} style={inputStyle} />
        
        <hr style={{ width: '100%', margin: '5px 0' }} />
        <h4>Pricing & Period</h4>
        <label>Billing Days:</label>
        <input type="text" name="billingDays" value={invoiceData.billingDays} onChange={handleInputChange} style={inputStyle} />
        <label>Per Day Amount (Rs.):</label>
        <input type="number" step="any" name="perDayAmount" value={invoiceData.perDayAmount} onChange={handleInputChange} style={inputStyle} />
        <label>Override Total Amount:</label>
        <input type="number" step="any" name="overrideAmount" value={invoiceData.overrideAmount} onChange={handleInputChange} style={inputStyle} />
        <label>Consultant Role:</label>
        <input name="role" value={invoiceData.role} onChange={handleInputChange} style={inputStyle} />
        <label>Agreement Date:</label>
        <input type="date" name="agreementDate" value={invoiceData.agreementDate} onChange={handleInputChange} style={inputStyle} />
        <label>Start Date:</label>
        <input type="date" name="startDate" value={invoiceData.startDate} onChange={handleInputChange} style={inputStyle} />
        <label>End Date:</label>
        <input type="date" name="endDate" value={invoiceData.endDate} onChange={handleInputChange} style={inputStyle} />

        <hr style={{ width: '100%', margin: '5px 0' }} />
        <h4>Upload Signature/Logo</h4>
        <input type="file" accept="image/*" onChange={handleFileChange} style={inputStyle} />

        <hr style={{ width: '100%', margin: '5px 0' }} />
        <h4>Recipient Address</h4>
        <input name="recipientCompany" placeholder="Company Name" value={invoiceData.recipientCompany} onChange={handleInputChange} style={inputStyle} />
        <input name="recipientAddressLine1" placeholder="Address Line 1" value={invoiceData.recipientAddressLine1} onChange={handleInputChange} style={inputStyle} />
        <input name="recipientAddressLine2" placeholder="Address Line 2" value={invoiceData.recipientAddressLine2} onChange={handleInputChange} style={inputStyle} />
        <input name="recipientCityPin" placeholder="City & Pincode" value={invoiceData.recipientCityPin} onChange={handleInputChange} style={inputStyle} />
        <input name="recipientName" placeholder="Attention Name" value={invoiceData.recipientName} onChange={handleInputChange} style={inputStyle} />
        
        <hr style={{ width: '100%', margin: '10px 0' }} />
        <h4>Banking Details</h4>
        <input name="accountHolderName" placeholder="Account Holder" value={invoiceData.accountHolderName} onChange={handleInputChange} style={inputStyle} />
        <input name="bankName" placeholder="Bank Name" value={invoiceData.bankName} onChange={handleInputChange} style={inputStyle} />
        <input name="accountNumber" placeholder="Account Number" value={invoiceData.accountNumber} onChange={handleInputChange} style={inputStyle} />
        <input name="ifsc" placeholder="IFSC Code" value={invoiceData.ifsc} onChange={handleInputChange} style={inputStyle} />
        <input name="branch" placeholder="Branch" value={invoiceData.branch} onChange={handleInputChange} style={inputStyle} />
        
        <button onClick={handleDownload} style={btnStyle}>Download Document</button>
      </div>
      <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center' }}>
        <h3>Live Document Preview</h3>
        <div ref={previewContainerRef} style={{ width: '800px', minHeight: '1000px', border: '1px solid #ccc', backgroundColor: '#ffffff', padding: '10px' }} />
      </div>
    </div>
  );
};

const inputStyle = { padding: '6px', fontSize: '14px', borderRadius: '4px', border: '1px solid #ccc', width: '100%', marginBottom: '5px' };
const btnStyle = { padding: '12px', marginTop: '15px', backgroundColor: '#28a745', color: '#fff', border: 'none', borderRadius: '4px', cursor: 'pointer', fontWeight: 'bold' };

export default DynamicInvoiceGenerator;