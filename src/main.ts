import './style.css';
import { App } from './ui/app';

window.addEventListener('DOMContentLoaded', () => {
  // The WebView's own context menu is replaced by Pagely's menus (inputs keep theirs).
  window.addEventListener('contextmenu', (e) => {
    const t = e.target as HTMLElement;
    if (!(t instanceof HTMLInputElement || t instanceof HTMLTextAreaElement)) e.preventDefault();
  });
  // Dropping a file outside the document must not navigate the window away.
  window.addEventListener('dragover', (e) => e.preventDefault());
  window.addEventListener('drop', (e) => e.preventDefault());
  (window as any).pagely = new App();
});
