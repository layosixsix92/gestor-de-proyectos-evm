import React from 'react';
import ReactDOM from 'react-dom/client';
import './index.css';  // ← AGREGAR ESTA LÍNEA
import App from './App';

ReactDOM.createRoot(document.getElementById('root')).render(
  <React.StrictMode>
    <App />
  </React.StrictMode>
);