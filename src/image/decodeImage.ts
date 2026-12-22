export const IMAGE_EXTS = ['jpg', 'jpeg', 'png', 'webp', 'bmp']

export async function decodeImage(file: File): Promise<ImageBitmap> {
  try {
    return await createImageBitmap(file, { imageOrientation: 'from-image' })
  } catch (cause) {
    const hint = /\.hei[cf]$/i.test(file.name) ? ' Hãy đổi ảnh sang JPG.' : ''
    throw new Error(`Không thể đọc ảnh "${file.name}".${hint}`, { cause })
  }
}
