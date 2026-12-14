import '../css/style.css';
import 'pptx-vanilla-viewer/styles.css';
import { App } from './app';
import spriteUrl from '../assets/icons/sprite.svg?url';

const app = new App();
app.start(spriteUrl).catch((error: unknown) => {
    console.error('Failed to start Open PPT.', error);
    const status = document.querySelector('#status');
    if (status !== null) {
        status.textContent = 'Open PPT failed to load — see the browser console.';
    }
});
