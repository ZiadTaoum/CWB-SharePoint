import * as React from 'react';

export const NeutralIcon: React.FC = () => (
  <svg width="100%" height="100%" viewBox="0 0 200 200">
    <circle cx="100" cy="100" r="100" fill="#E0E0E0" />
    <circle cx="100" cy="70" r="40" fill="#BDBDBD" />
    <path d="M30 180c10-40 40-60 70-60s60 20 70 60" fill="#BDBDBD" />
  </svg>
);

export const MaleIcon: React.FC = () => (
  <svg width="100%" height="100%" viewBox="0 0 200 200">
    <circle cx="100" cy="100" r="100" fill="#D6E4F0" />
    <circle cx="100" cy="70" r="38" fill="#8FAEC9" />
    <path d="M40 180c8-38 35-58 60-58s52 20 60 58" fill="#8FAEC9" />
  </svg>
);

export const FemaleIcon: React.FC = () => (
  <svg width="100%" height="100%" viewBox="0 0 200 200">
    <circle cx="100" cy="100" r="100" fill="#F3DDEB" />
    <circle cx="100" cy="70" r="38" fill="#D39BC8" />
    <path d="M35 180c12-36 38-56 65-56s53 20 65 56" fill="#D39BC8" />
  </svg>
);
