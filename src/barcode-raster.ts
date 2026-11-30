import { code128, code39, ean13, ean8, itf14, japanpost, qrcode, rationalizedCodabar, upca, upce } from '@bwip-js/browser';
import { barcodeCheckDigitLengths, barcodeTypes, type BarcodeValue } from './merge-barcode';

const encoders = {
  QR: qrcode, CODE128: code128, CODE39: code39, UPCA: upca, UPCE: upce,
  EAN13: ean13, EAN8: ean8, JAN13: ean13, JAN8: ean8, ITF14: itf14,
  CASE: itf14, NW7: rationalizedCodabar, JPPOST: japanpost,
};
const pixelToEmu = 914400 / 300;

export async function renderBarcode({ field, data, recipient }: BarcodeValue) {
  const { code, options, column } = field;
  const dotScale = code === 'JPPOST' ? 8 : 4;
  const isQr = code === 'QR';
  let canvas = document.createElement('canvas');
  const invalid = () => new Error(`Recipient ${recipient} needs a valid ${barcodeTypes[code]} value in “${column}”.`);
  if (data.length > (isQr ? 2953 : 120)) throw invalid();
  let text = data;
  if (options.fixCheckDigit && text.length === barcodeCheckDigitLengths[code] && /^\d+$/.test(text)) {
    // The encoder computes the check digit from the same payload as Word.
    text = text.slice(0, -1);
  }
  if (code === 'UPCE' && /^\d{6}$/.test(text)) text = '0' + text;
  if (code === 'NW7' && options.startStop && /^[\d$+./:\-]+$/.test(text)) text = 'A' + text + 'A';
  if (code === 'JPPOST' && !/^\d{7}[\dA-Z-]*$/.test(text)) throw invalid();
  const defaultHeight = (code === 'CODE39' || code === 'CODE128') ? 510 : undefined;
  // About 3.5 mm leaves room for raster rounding within the 10-point postal range.
  const height = options.height ?? (code === 'JPPOST' ? 200 : defaultHeight);
  try {
    const settings = {
      bcid: '', text, scale: dotScale, padding: isQr ? 4 : 12,
      backgroundcolor: options.background ?? 'ffffff', barcolor: options.foreground ?? '000000',
      textcolor: options.foreground ?? '000000', eclevel: options.correction ?? 'M',
      ...(height !== undefined && !isQr ? { height: height * 25.4 / 1440 } : {}),
      ...(!isQr && { includetext: options.showText }),
      ...(code === 'CODE39' && { includestartstop: options.startStop }),
      ...(code === 'NW7' && { altstartstop: /^[ENT*].*[ENT*]$/.test(text) }),
    };
    encoders[code](canvas, settings);
  } catch {
    throw invalid();
  }
  let imageScale: number;
  if (isQr) {
    imageScale = (options.height ? options.height * 635 / canvas.height : Math.max(pixelToEmu, 914400 / canvas.height)) *
      (options.scale ?? 100) / 100;
    if (options.showText) {
      const labeled = document.createElement('canvas');
      labeled.width = canvas.width;
      labeled.height = canvas.height + 28;
      const context = labeled.getContext('2d')!;
      context.fillStyle = '#' + (options.background ?? 'ffffff');
      context.fillRect(0, 0, labeled.width, labeled.height);
      context.drawImage(canvas, 0, 0);
      context.font = '20px sans-serif';
      context.textAlign = 'center';
      context.fillStyle = '#' + (options.foreground ?? '000000');
      context.fillText(data, labeled.width / 2, labeled.height - 7, labeled.width - 8);
      canvas = labeled;
    }
  } else {
    // BWIPP's scale multiplies its 72dpi base. Preserve the requested bar height.
    imageScale = 914400 / (72 * dotScale) * (options.scale ?? 100) / 100;
  }
  if (options.rotation) {
    const rotated = document.createElement('canvas');
    [rotated.width, rotated.height] = options.rotation % 2 ? [canvas.height, canvas.width] : [canvas.width, canvas.height];
    const context = rotated.getContext('2d')!;
    context.translate(rotated.width / 2, rotated.height / 2);
    context.rotate(options.rotation * Math.PI / 2);
    context.drawImage(canvas, -canvas.width / 2, -canvas.height / 2);
    canvas = rotated;
  }
  const bitmap = await new Promise<Blob>((resolve, reject) => {
    canvas.toBlob((image) => image ? resolve(image) : reject(new Error('Quire could not encode the merged barcode image.')), 'image/png');
  });
  return { bitmap, width: Math.round(canvas.width * imageScale), height: Math.round(canvas.height * imageScale) };
}
