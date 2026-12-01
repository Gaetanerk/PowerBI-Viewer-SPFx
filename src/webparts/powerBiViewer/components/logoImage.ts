/**
 * Dimensions maximales du logo enregistré. Il est affiché sur 40 px de haut et jusqu'à 240 px de large : trois fois
 * ces dimensions restent nettes sur les écrans haute densité. Les proportions d'origine sont conservées.
 */
export const LOGO_MAX_HEIGHT: number = 120;
export const LOGO_MAX_WIDTH: number = 720;
/** Taille maximale du fichier source accepté (avant réduction). */
export const LOGO_MAX_SOURCE_BYTES: number = 10 * 1024 * 1024;

/**
 * Réduit une image chargée depuis le poste et la convertit en data URL PNG (quelques Ko), enregistrée directement
 * dans les propriétés de la WebPart : aucun fichier à déposer dans une bibliothèque ni droit supplémentaire.
 */
export function resizeImageToDataUrl(
  file: Blob,
  maxWidth: number = LOGO_MAX_WIDTH,
  maxHeight: number = LOGO_MAX_HEIGHT
): Promise<string> {
  if (file.size > LOGO_MAX_SOURCE_BYTES) {
    return Promise.reject(new Error('Image trop volumineuse'));
  }
  return new Promise<string>((resolve, reject) => {
    const objectUrl = URL.createObjectURL(file);
    const image = new Image();
    image.onload = () => {
      try {
        // Une image SVG sans dimensions intrinsèques est dessinée au format carré.
        const width = image.naturalWidth || maxHeight;
        const height = image.naturalHeight || maxHeight;
        const ratio = Math.min(1, maxWidth / width, maxHeight / height);
        const canvas = document.createElement('canvas');
        canvas.width = Math.max(1, Math.round(width * ratio));
        canvas.height = Math.max(1, Math.round(height * ratio));
        const context = canvas.getContext('2d');
        if (!context) {
          throw new Error('Canvas indisponible');
        }
        context.drawImage(image, 0, 0, canvas.width, canvas.height);
        resolve(canvas.toDataURL('image/png'));
      } catch (error) {
        reject(error);
      } finally {
        URL.revokeObjectURL(objectUrl);
      }
    };
    image.onerror = () => {
      URL.revokeObjectURL(objectUrl);
      reject(new Error('Image illisible'));
    };
    image.src = objectUrl;
  });
}
