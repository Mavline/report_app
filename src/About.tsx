import React from 'react';

const About = () => (
  <main className="App" style={{ justifyContent: 'flex-start' }}>
    <section className="App-header" style={{ textAlign: 'left' }}>
      <h1 style={{ color: '#61dafb' }}>Manager Excel Report</h1>
      <p>This browser tool works with one Excel workbook and two selected sheets.</p>
      <p>Choose the sheets, map their fields, merge the selected data, review the preview, and export the resulting Excel report.</p>
      <a href="#tool" className="App-link">Return to the tool</a>
    </section>
  </main>
);

export default About;
