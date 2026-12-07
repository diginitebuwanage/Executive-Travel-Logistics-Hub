import PDFDocument from 'pdfkit';

export function generateSampleFlightReceiptPdf(): Promise<Buffer> {
  return new Promise((resolve, reject) => {
    const doc = new PDFDocument({
      size: 'A4',
      margin: 48,
      info: {
        Title: 'British Airways E-Ticket Receipt - XK92LP',
        Author: 'British Airways',
      },
    });

    const chunks: Buffer[] = [];
    doc.on('data', (chunk: Buffer) => chunks.push(chunk));
    doc.on('end', () => resolve(Buffer.concat(chunks)));
    doc.on('error', reject);

    // Outer frame border
    doc.rect(36, 36, 523, 390).lineWidth(1.5).stroke('#1B365D');

    // Header band
    doc.rect(36, 36, 523, 52).fill('#1B365D');
    doc
      .fillColor('#FFFFFF')
      .font('Helvetica-Bold')
      .fontSize(15)
      .text('BRITISH AIRWAYS — E-TICKET RECEIPT', 56, 54);

    // Booking metadata
    doc
      .fillColor('#0F172A')
      .font('Helvetica-Bold')
      .fontSize(10)
      .text('Booking Reference (PNR): ', 56, 108, { continued: true })
      .font('Helvetica')
      .text('XK92LP    |    ', { continued: true })
      .font('Helvetica-Bold')
      .text('Ticket #: ', { continued: true })
      .font('Helvetica')
      .text('125-8849201142');

    doc.moveTo(56, 130).lineTo(539, 130).lineWidth(0.75).stroke('#CBD5E1');

    // Passenger & Cabin
    doc
      .font('Helvetica-Bold')
      .fontSize(10)
      .text('Passenger: ', 56, 146, { continued: true })
      .font('Helvetica')
      .text('ALEX VANCE (EXECUTIVE VP)');

    doc
      .font('Helvetica-Bold')
      .text('Cabin: ', 56, 164, { continued: true })
      .font('Helvetica')
      .text('Club World (Business)    |    ', { continued: true })
      .font('Helvetica-Bold')
      .text('Seat: ', { continued: true })
      .font('Helvetica')
      .text('4A (Window)');

    // Flight table header
    const tableTop = 196;
    doc.rect(56, tableTop, 483, 26).fill('#1B365D');
    doc.fillColor('#FFFFFF').font('Helvetica-Bold').fontSize(9.5);
    doc.text('Flight', 66, tableTop + 8);
    doc.text('Date', 132, tableTop + 8);
    doc.text('Route', 216, tableTop + 8);
    doc.text('Time', 432, tableTop + 8);

    // Flight row
    const rowTop = tableTop + 26;
    doc.rect(56, rowTop, 483, 38).fill('#F8FAFC');
    doc.moveTo(56, rowTop + 38).lineTo(539, rowTop + 38).lineWidth(0.75).stroke('#CBD5E1');

    doc.fillColor('#0F172A').font('Helvetica-Bold').fontSize(9.5).text('BA 204', 66, rowTop + 13);
    doc.font('Helvetica').text('10 Dec 2026', 132, rowTop + 13);
    doc.text('Colombo (CMB) -> London Heathrow (LHR T5)', 216, rowTop + 13, { width: 206 });
    doc.text('02:15 -> 08:40 GMT', 432, rowTop + 13);

    // Fare & Payment
    doc
      .fillColor('#0F172A')
      .font('Helvetica-Bold')
      .fontSize(10)
      .text('Total Fare Paid: ', 56, 286, { continued: true })
      .font('Helvetica')
      .text('USD 3,420.00 (Corporate Amex ****4019)');

    doc
      .fillColor('#475569')
      .font('Helvetica')
      .fontSize(9)
      .text(
        'Baggage Allowance: 2 x 32kg Checked + 1 Cabin Bag + 1 Personal Item · Priority Fast Track LHR T5',
        56,
        312
      );

    doc
      .fillColor('#64748B')
      .fontSize(8.5)
      .text(
        'Issued electronically for corporate travel accounting. Present passport and PNR XK92LP at check-in.',
        56,
        388
      );

    doc.end();
  });
}
