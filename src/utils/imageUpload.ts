import type { CellImage } from '../types/spreadsheet';

const MAX_IMAGE_BYTES = 5 * 1024 * 1024; // 5MB
const ALLOWED_MIME_TYPES = new Set([
  'image/png',
  'image/jpeg',
  'image/jpg',
  'image/webp',
  'image/gif',
]);

function readFileAsDataUrl(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      if (typeof reader.result === 'string') {
        resolve(reader.result);
      } else {
        reject(new Error('读取图片数据失败'));
      }
    };
    reader.onerror = () => reject(new Error('读取本地图片失败'));
    reader.readAsDataURL(file);
  });
}

export async function uploadSpreadsheetImage(
  file: File,
  authToken?: string
): Promise<CellImage> {
  if (!ALLOWED_MIME_TYPES.has(file.type)) {
    throw new Error('仅支持 PNG、JPG、WEBP 或 GIF 格式图片');
  }
  if (file.size > MAX_IMAGE_BYTES) {
    throw new Error('单张图片大小不能超过 5 MB');
  }

  const dataUrl = await readFileAsDataUrl(file);
  const headers: Record<string, string> = { 'Content-Type': 'application/json' };
  if (authToken) {
    headers.Authorization = `Bearer ${authToken}`;
  }
  const res = await fetch('/api/uploads/image', {
    method: 'POST',
    headers,
    body: JSON.stringify({
      dataUrl,
      name: file.name || 'image.png',
    }),
  });

  const payload = (await res.json().catch(() => ({}))) as {
    image?: CellImage;
    error?: string;
  };
  if (!res.ok || !payload.image) {
    throw new Error(payload.error || '图片上传失败');
  }
  return payload.image;
}
