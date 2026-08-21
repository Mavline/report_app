import React, { useEffect, useState } from 'react';
import ReactDOM from 'react-dom/client';
import './index.css';
import App from './App';
import About from './About';
import reportWebVitals from './reportWebVitals';

const Shell = () => {
  const [isAbout, setIsAbout] = useState(() => window.location.hash === '#about');

  useEffect(() => {
    const updateView = () => setIsAbout(window.location.hash === '#about');
    window.addEventListener('hashchange', updateView);
    return () => window.removeEventListener('hashchange', updateView);
  }, []);

  return (
    <>
      <nav style={{ width: '100%', padding: '1rem 2rem', boxSizing: 'border-box', display: 'flex', gap: '1.5rem', backgroundColor: '#282c34' }}>
        <a href="#tool" style={{ color: '#61dafb', textDecoration: 'none' }}>Tool</a>
        <a href="#about" style={{ color: '#61dafb', textDecoration: 'none' }}>About</a>
      </nav>
      {isAbout ? <About /> : <App />}
    </>
  );
};

const root = ReactDOM.createRoot(
  document.getElementById('root') as HTMLElement
);
root.render(
  <React.StrictMode>
    <Shell />
  </React.StrictMode>
);

// If you want to start measuring performance in your app, pass a function
// to log results (for example: reportWebVitals(console.log))
// or send to an analytics endpoint. Learn more: https://bit.ly/CRA-vitals
reportWebVitals();
