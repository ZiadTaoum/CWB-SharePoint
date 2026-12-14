$(document).ready(() => {
  // Default image for empty src
  document.querySelectorAll<HTMLImageElement>('.event-gallery-image').forEach(img => {
    if (!img.getAttribute("src") || img.getAttribute("src")?.trim() === "") {
      img.src = '/sites/DubaiHealth/Assets/DubaiHealth/images/default-thumb.jpg';
    }
  });

  // Default label (Arabic)
  document.querySelectorAll<HTMLElement>('.event-gallery-label.hide-en').forEach(label => {
    if (!label.textContent?.trim()) {
      label.textContent = 'بدون صور';
    }
  });

  // Default label (English)
  document.querySelectorAll<HTMLElement>('.event-gallery-label.hide-ar').forEach(label => {
    if (!label.textContent?.trim()) {
      label.textContent = 'Without photos';
    }
  });
});
