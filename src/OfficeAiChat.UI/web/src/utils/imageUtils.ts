import type { PendingImage } from '../types/models';

export const MAX_PENDING_IMAGES = 4;
export const MAX_IMAGE_FILE_BYTES = 12 * 1024 * 1024;

export function isSafeImageDataUrl(url?: string | null): url is string {
  return (
    typeof url === 'string' &&
    /^data:image\/(?:png|jpeg|jpg|webp|gif|bmp);base64,[A-Za-z0-9+/=]+$/i.test(url.trim())
  );
}

export function pinSnippet(text?: string | null): string {
  return (text || '').replace(/\s+/g, ' ').trim();
}

export async function readPendingImageFiles(
  fileList: FileList | File[],
  existingCount: number
): Promise<{ added: PendingImage[]; errors: string[] }> {
  const files = Array.from(fileList).filter((f) => f && f.type && f.type.startsWith('image/'));
  const added: PendingImage[] = [];
  const errors: string[] = [];

  for (const file of files) {
    if (existingCount + added.length >= MAX_PENDING_IMAGES) {
      errors.push(`Chỉ đính kèm tối đa ${MAX_PENDING_IMAGES} ảnh mỗi lượt.`);
      break;
    }
    if (file.size > MAX_IMAGE_FILE_BYTES) {
      errors.push(`Ảnh "${file.name}" vượt quá 12 MB.`);
      continue;
    }

    const dataUrl = await new Promise<string>((resolve) => {
      const reader = new FileReader();
      reader.onload = () => resolve(typeof reader.result === 'string' ? reader.result : '');
      reader.onerror = () => resolve('');
      reader.readAsDataURL(file);
    });

    if (isSafeImageDataUrl(dataUrl)) {
      added.push({
        id: `img_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`,
        dataUrl,
        label: file.name || `Ảnh dán #${existingCount + added.length + 1}`
      });
    }
  }

  return { added, errors };
}
