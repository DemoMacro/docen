export function sparseCheckoutPattern(file: string): string {
  return file.replace(/[\\[\]*?]/g, "\\$&");
}
