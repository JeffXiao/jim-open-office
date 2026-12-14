import '../css/style.css';
import 'superdoc/style.css';
import { App } from './app';
import spriteUrl from '../assets/icons/sprite.svg?url';

const app = new App();
app.start(spriteUrl).catch((error: unknown) => {
    console.error('Failed to start Open Word.', error);
    const status = document.querySelector('#status');
    if (status !== null) {
        status.textContent = 'Open Word failed to load — see the browser console.';
    }
});
