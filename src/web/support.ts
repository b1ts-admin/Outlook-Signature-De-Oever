const options = document.querySelectorAll<HTMLButtonElement>('[data-choice]');
for (const option of options) {
  option.addEventListener('click', () => {
    for (const button of options) {
      const current = button === option;
      button.setAttribute('aria-pressed', String(current));
      const panel = document.getElementById(button.dataset.choice ?? '');
      if (panel) panel.hidden = !current;
    }
  });
}
export {};
