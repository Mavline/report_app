import React from 'react';
import { render, screen } from '@testing-library/react';
import App from './App';

test('renders Manager Excel Report heading', () => {
  render(<App />);
  expect(screen.getByRole('heading', { name: 'Manager Excel Report' })).toBeInTheDocument();
});
