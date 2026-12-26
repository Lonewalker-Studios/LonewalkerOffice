import { createRoot } from 'react-dom/client';
import App from './app/App';
import { startFonts } from './app/fonts';
import './styles.css';

startFonts();
createRoot(document.getElementById('root')!).render(<App />);
