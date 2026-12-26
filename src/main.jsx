import './storage-shim.js';
import { installFetchInterceptor } from './ai/handler.js';
import { createRoot } from 'react-dom/client';
import App from './App.jsx';
import SettingsPanel from './ai/SettingsPanel.jsx';

window.fetch.__real = window.fetch.bind(window);
installFetchInterceptor();
createRoot(document.getElementById('root')).render(<><App /><SettingsPanel /></>);
