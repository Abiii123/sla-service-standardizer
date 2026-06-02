import openpyxl
import json
import os

def main():
    excel_path = 'Instio Services list with TAT updatd.xlsx'
    if not os.path.exists(excel_path):
        print(f"Excel file not found at {excel_path}")
        return

    # 1. Read all 496 services directly from Excel (excluding first row header)
    wb = openpyxl.load_workbook(excel_path, read_only=True)
    sheet = wb.active
    
    # Extract non-null row values from column 2 (index 1), skipping the header
    services_list = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        val = row[1]
        if val is not None:
            services_list.append(str(val).strip())
            
    print(f"Loaded {len(services_list)} services from Excel (skipping row 1 header).")

    # 2. Write them to standardservicenames_fixed.txt in their exact order
    with open('standardservicenames_fixed.txt', 'w', encoding='utf-8') as f_out:
        f_out.write('\n'.join(services_list) + '\n')
    print("Successfully wrote 496 services to standardservicenames_fixed.txt")

    # Save to unique_services.json for tracking
    with open('unique_services.json', 'w', encoding='utf-8') as json_out:
        json_out.write(json.dumps(services_list, indent=2))

    # Format standard services as a JavaScript array string
    services_js_array = json.dumps(services_list, indent=2)

    # 3. HTML Code template
    html_template = """<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>HotelOps Services Master Matcher & Standardizer</title>
  
  <!-- Google Fonts -->
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&family=Outfit:wght@300;400;500;600;700;800&family=Fira+Code:wght@400;500&display=swap" rel="stylesheet">
  
  <!-- React and ReactDOM -->
  <script src="https://unpkg.com/react@18/umd/react.development.js"></script>
  <script src="https://unpkg.com/react-dom@18/umd/react-dom.development.js"></script>
  
  <!-- Babel -->
  <script src="https://unpkg.com/@babel/standalone/babel.min.js"></script>
  
  <!-- TailwindCSS -->
  <script src="https://cdn.tailwindcss.com"></script>
  
  <!-- Inline SVG Icon Renderer (Lucide replaced to prevent DOM mutation crashes) -->

  <script>
    tailwind.config = {
      theme: {
        extend: {
          fontFamily: {
            sans: ['Inter', 'sans-serif'],
            display: ['Outfit', 'sans-serif'],
            mono: ['Fira Code', 'monospace']
          },
          colors: {
            brand: {
              50: '#f0fdfa',
              100: '#ccfbf1',
              400: '#2dd4bf',
              500: '#14b8a6',
              600: '#0d9488',
              700: '#0f766e',
              900: '#134e4a',
            },
            dark: {
              950: '#030712',
              900: '#0b0f19',
              800: '#131b2e',
              700: '#1e294b',
              600: '#334155',
            }
          },
          animation: {
            'pulse-subtle': 'pulseSubtle 2s infinite',
            'slide-up': 'slideUp 0.4s ease-out forwards',
          },
          keyframes: {
            pulseSubtle: {
              '0%, 100%': { opacity: '1', transform: 'scale(1)' },
              '50%': { opacity: '0.85', transform: 'scale(1.01)' }
            },
            slideUp: {
              '0%': { opacity: '0', transform: 'translateY(12px)' },
              '100%': { opacity: '1', transform: 'translateY(0)' }
            }
          }
        }
      }
    }
  </script>

  <style>
    body {
      background-color: #030712;
      color: #f8fafc;
      font-family: 'Inter', sans-serif;
    }
    
    .glass-panel {
      background: rgba(11, 15, 25, 0.75);
      backdrop-filter: blur(20px);
      -webkit-backdrop-filter: blur(20px);
      border: 1px solid rgba(255, 255, 255, 0.05);
      box-shadow: 0 10px 40px 0 rgba(0, 0, 0, 0.5);
    }

    .glass-card {
      background: rgba(30, 41, 75, 0.2);
      backdrop-filter: blur(10px);
      border: 1px solid rgba(255, 255, 255, 0.04);
    }
    
    .glass-input {
      background: rgba(3, 7, 18, 0.9);
      border: 1px solid rgba(255, 255, 255, 0.08);
      color: white;
      transition: all 0.25s ease;
    }

    .glass-input:focus {
      border-color: #14b8a6;
      box-shadow: 0 0 12px rgba(20, 184, 166, 0.25);
      outline: none;
    }

    .dropzone-active {
      border-color: #14b8a6;
      background: rgba(20, 184, 166, 0.05);
    }

    /* Scrollbar */
    ::-webkit-scrollbar {
      width: 6px;
      height: 6px;
    }
    ::-webkit-scrollbar-track {
      background: #030712;
    }
    ::-webkit-scrollbar-thumb {
      background: #1e294b;
      border-radius: 9999px;
    }
    ::-webkit-scrollbar-thumb:hover {
      background: #334155;
    }
  </style>
  <script>
    window.addEventListener('error', function(event) {
      // Post error back to local python logging server
      fetch('http://localhost:8000/log-error', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          type: 'error',
          message: event.message,
          filename: event.filename,
          lineno: event.lineno,
          colno: event.colno,
          stack: event.error ? event.error.stack : 'No stack trace available'
        })
      }).catch(err => {});

      const errorDiv = document.createElement('div');
      errorDiv.style.position = 'fixed';
      errorDiv.style.top = '0';
      errorDiv.style.left = '0';
      errorDiv.style.width = '100vw';
      errorDiv.style.height = '100vh';
      errorDiv.style.backgroundColor = '#0b0f19';
      errorDiv.style.color = '#f8fafc';
      errorDiv.style.zIndex = '99999';
      errorDiv.style.padding = '40px';
      errorDiv.style.fontFamily = 'monospace';
      errorDiv.style.overflow = 'auto';
      errorDiv.innerHTML = `
        <div style="max-width: 800px; margin: 0 auto; background: rgba(30, 41, 75, 0.4); padding: 30px; border-radius: 12px; border: 1px solid rgba(239, 68, 68, 0.2); box-shadow: 0 10px 30px rgba(0,0,0,0.5);">
          <h1 style="color: #ef4444; font-size: 24px; margin-top: 0;">⚠️ Application Runtime Error</h1>
          <p style="color: #94a3b8; font-size: 14px;">The application encountered an unexpected error. Please share this information with support to fix it.</p>
          <hr style="border: 0; border-top: 1px solid rgba(255,255,255,0.1); margin: 20px 0;" />
          <h3 style="color: #f1f5f9; font-size: 16px; margin-bottom: 8px;">Error Message:</h3>
          <pre style="background: #030712; padding: 15px; border-radius: 6px; border: 1px solid rgba(255,255,255,0.05); color: #f87171; white-space: pre-wrap; font-size: 13px;">${event.message}</pre>
          <h3 style="color: #f1f5f9; font-size: 16px; margin-top: 20px; margin-bottom: 8px;">Stack Trace:</h3>
          <pre style="background: #030712; padding: 15px; border-radius: 6px; border: 1px solid rgba(255,255,255,0.05); color: #cbd5e1; white-space: pre-wrap; font-size: 12px; max-height: 300px; overflow: auto;">${event.error ? event.error.stack : 'No stack trace available'}</pre>
          <button onclick="location.reload()" style="margin-top: 20px; background: #14b8a6; color: white; border: none; padding: 10px 20px; border-radius: 6px; font-weight: bold; cursor: pointer; font-family: sans-serif; transition: background 0.2s;">Reload Application</button>
        </div>
      `;
      document.body.appendChild(errorDiv);
    });
    window.addEventListener('unhandledrejection', function(event) {
      // Post error back to local python logging server
      fetch('http://localhost:8000/log-error', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          type: 'unhandledrejection',
          message: event.reason ? (event.reason.message || String(event.reason)) : 'Unknown reason',
          stack: event.reason ? event.reason.stack : 'No stack trace available'
        })
      }).catch(err => {});

      const errorDiv = document.createElement('div');
      errorDiv.style.position = 'fixed';
      errorDiv.style.top = '0';
      errorDiv.style.left = '0';
      errorDiv.style.width = '100vw';
      errorDiv.style.height = '100vh';
      errorDiv.style.backgroundColor = '#0b0f19';
      errorDiv.style.color = '#f8fafc';
      errorDiv.style.zIndex = '99999';
      errorDiv.style.padding = '40px';
      errorDiv.style.fontFamily = 'monospace';
      errorDiv.style.overflow = 'auto';
      errorDiv.innerHTML = `
        <div style="max-width: 800px; margin: 0 auto; background: rgba(30, 41, 75, 0.4); padding: 30px; border-radius: 12px; border: 1px solid rgba(239, 68, 68, 0.2); box-shadow: 0 10px 30px rgba(0,0,0,0.5);">
          <h1 style="color: #ef4444; font-size: 24px; margin-top: 0;">⚠️ Unhandled Promise Rejection</h1>
          <p style="color: #94a3b8; font-size: 14px;">The application encountered an unexpected promise rejection.</p>
          <hr style="border: 0; border-top: 1px solid rgba(255,255,255,0.1); margin: 20px 0;" />
          <h3 style="color: #f1f5f9; font-size: 16px; margin-bottom: 8px;">Rejection Reason:</h3>
          <pre style="background: #030712; padding: 15px; border-radius: 6px; border: 1px solid rgba(255,255,255,0.05); color: #f87171; white-space: pre-wrap; font-size: 13px;">${event.reason ? (event.reason.message || event.reason) : 'Unknown reason'}</pre>
          <button onclick="location.reload()" style="margin-top: 20px; background: #14b8a6; color: white; border: none; padding: 10px 20px; border-radius: 6px; font-weight: bold; cursor: pointer; font-family: sans-serif; transition: background 0.2s;">Reload Application</button>
        </div>
      `;
      document.body.appendChild(errorDiv);
    });
  </script>
</head>
<body class="antialiased min-h-screen flex flex-col font-sans">
  <div id="root" class="flex-grow flex flex-col"></div>

  <script type="text/babel">
    const { useState, useEffect, useRef, useMemo } = React;

    // --- Hardcoded 496 Standard Services from Excel ---
    const STANDARD_SERVICES = __SERVICES_PLACEHOLDER__;

    // --- Reusable Inline SVG Icon Component (Eliminates Lucide & React DOM mismatch crashes) ---
    const Icon = ({ name, className = "w-5 h-5", ...props }) => {
      const icons = {
        "check-square": (
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className} {...props}>
            <polyline points="9 11 12 14 22 4"></polyline>
            <path d="M21 12v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11"></path>
          </svg>
        ),
        "database": (
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className} {...props}>
            <ellipse cx="12" cy="5" rx="9" ry="3"></ellipse>
            <path d="M3 5v14c0 1.66 4 3 9 3s9-1.34 9-3V5"></path>
            <path d="M3 12c0 1.66 4 3 9 3s9-1.34 9-3"></path>
          </svg>
        ),
        "rotate-ccw": (
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className} {...props}>
            <path d="M3 12a9 9 0 1 0 9-9 9.75 9.75 0 0 0-6.74 2.74L3 8"></path>
            <polyline points="3 3 3 8 8 8"></polyline>
          </svg>
        ),
        "alert-triangle": (
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className} {...props}>
            <path d="m21.73 18-8-14a2 2 0 0 0-3.48 0l-8 14A2 2 0 0 0 4 21h16a2 2 0 0 0 1.73-3Z"></path>
            <line x1="12" y1="9" x2="12" y2="13"></line>
            <line x1="12" y1="17" x2="12.01" y2="17"></line>
          </svg>
        ),
        "alert-circle": (
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className} {...props}>
            <circle cx="12" cy="12" r="10"></circle>
            <line x1="12" y1="8" x2="12" y2="12"></line>
            <line x1="12" y1="16" x2="12.01" y2="16"></line>
          </svg>
        ),
        "info": (
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className} {...props}>
            <circle cx="12" cy="12" r="10"></circle>
            <line x1="12" y1="16" x2="12" y2="12"></line>
            <line x1="12" y1="8" x2="12.01" y2="8"></line>
          </svg>
        ),
        "check-circle": (
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className} {...props}>
            <path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"></path>
            <polyline points="22 4 12 14.01 9 11.01"></polyline>
          </svg>
        ),
        "x": (
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className} {...props}>
            <line x1="18" y1="6" x2="6" y2="18"></line>
            <line x1="6" y1="6" x2="18" y2="18"></line>
          </svg>
        ),
        "shield-check": (
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className} {...props}>
            <path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"></path>
            <polyline points="9 11 11 13 15 9"></polyline>
          </svg>
        ),
        "sliders": (
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className} {...props}>
            <line x1="4" y1="21" x2="4" y2="14"></line>
            <line x1="4" y1="10" x2="4" y2="3"></line>
            <line x1="12" y1="21" x2="12" y2="12"></line>
            <line x1="12" y1="8" x2="12" y2="3"></line>
            <line x1="20" y1="21" x2="20" y2="16"></line>
            <line x1="20" y1="12" x2="20" y2="3"></line>
            <line x1="2" y1="14" x2="6" y2="14"></line>
            <line x1="10" y1="8" x2="14" y2="8"></line>
            <line x1="18" y1="16" x2="22" y2="16"></line>
          </svg>
        ),
        "play": (
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className} {...props}>
            <polygon points="5 3 19 12 5 21 5 3"></polygon>
          </svg>
        ),
        "file-json": (
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className} {...props}>
            <path d="M14.5 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7.5L14.5 2z"></path>
            <polyline points="14 2 14 8 20 8"></polyline>
            <path d="M10 12a1 1 0 0 0-1 1v1a1 1 0 0 1-1 1 1 1 0 0 1 1 1v1a1 1 0 0 0 1 1"></path>
            <path d="M14 12a1 1 0 0 1 1 1v1a1 1 0 0 0 1 1 1 1 0 0 0-1 1v1a1 1 0 0 1-1 1"></path>
          </svg>
        ),
        "copy": (
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className} {...props}>
            <rect x="9" y="9" width="13" height="13" rx="2" ry="2"></rect>
            <path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"></path>
          </svg>
        ),
        "download": (
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className} {...props}>
            <path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"></path>
            <polyline points="7 10 12 15 17 10"></polyline>
            <line x1="12" y1="15" x2="12" y2="3"></line>
          </svg>
        ),
        "search": (
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className} {...props}>
            <circle cx="11" cy="11" r="8"></circle>
            <line x1="21" y1="21" x2="16.65" y2="16.65"></line>
          </svg>
        ),
        "x-circle": (
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className} {...props}>
            <circle cx="12" cy="12" r="10"></circle>
            <line x1="15" y1="9" x2="9" y2="15"></line>
            <line x1="9" y1="9" x2="15" y2="15"></line>
          </svg>
        ),
        "maximize": (
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className} {...props}>
            <path d="M15 3h6v6"></path>
            <path d="M9 21H3v-6"></path>
            <line x1="21" y1="3" x2="14" y2="10"></line>
            <line x1="3" y1="21" x2="10" y2="14"></line>
          </svg>
        ),
        "minimize": (
          <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" className={className} {...props}>
            <path d="M4 14h6v6"></path>
            <path d="M20 10h-6V4"></path>
            <line x1="14" y1="10" x2="21" y2="3"></line>
            <line x1="10" y1="14" x2="3" y2="21"></line>
          </svg>
        )
      };
      return icons[name] || null;
    };

    // --- Fuzzy Matching Algorithms ---

    // 1. Levenshtein Distance
    function getLevenshtein(s1, s2) {
      if (s1 === s2) return 0;
      const len1 = s1.length;
      const len2 = s2.length;
      if (len1 === 0) return len2;
      if (len2 === 0) return len1;

      let prevRow = Array.from({ length: len2 + 1 }, (_, i) => i);
      let currRow = new Array(len2 + 1);

      for (let i = 1; i <= len1; i++) {
        currRow[0] = i;
        for (let j = 1; j <= len2; j++) {
          const cost = s1[i - 1] === s2[j - 1] ? 0 : 1;
          currRow[j] = Math.min(
            currRow[j - 1] + 1, // Insertion
            prevRow[j] + 1,     // Deletion
            prevRow[j - 1] + cost // Substitution
          );
        }
        prevRow = [...currRow];
      }
      return currRow[len2];
    }

    // Levenshtein Similarity Score (0.0 to 1.0)
    function getLevenshteinSimilarity(s1, s2) {
      const dist = getLevenshtein(s1, s2);
      const maxLen = Math.max(s1.length, s2.length);
      return maxLen === 0 ? 1.0 : 1.0 - dist / maxLen;
    }

    // 2. Jaro-Winkler Similarity
    function getJaroWinkler(s1, s2) {
      if (!s1 || !s2) return 0;
      s1 = s1.trim().toLowerCase();
      s2 = s2.trim().toLowerCase();
      if (s1 === s2) return 1.0;

      const len1 = s1.length;
      const len2 = s2.length;
      
      const matchWindow = Math.max(0, Math.floor(Math.max(len1, len2) / 2) - 1);
      const matches1 = new Array(len1).fill(false);
      const matches2 = new Array(len2).fill(false);

      let matches = 0;
      for (let i = 0; i < len1; i++) {
        const start = Math.max(0, i - matchWindow);
        const end = Math.min(len2 - 1, i + matchWindow);
        for (let j = start; j <= end; j++) {
          if (!matches2[j] && s1[i] === s2[j]) {
            matches1[i] = true;
            matches2[j] = true;
            matches++;
            break;
          }
        }
      }

      if (matches === 0) return 0.0;

      let transpositions = 0;
      let k = 0;
      for (let i = 0; i < len1; i++) {
        if (matches1[i]) {
          while (k < len2 && !matches2[k]) k++;
          if (k < len2 && s1[i] !== s2[k]) transpositions++;
          k++;
        }
      }

      const jaro = (matches / len1 + matches / len2 + (matches - transpositions / 2) / matches) / 3.0;
      
      // Winkler bonus
      let prefix = 0;
      const maxPrefix = Math.min(4, Math.min(len1, len2));
      for (let i = 0; i < maxPrefix; i++) {
        if (s1[i] === s2[i]) {
          prefix++;
        } else {
          break;
        }
      }

      return jaro + prefix * 0.1 * (1.0 - jaro);
    }

    // Category mismatch check to prevent cross-category false matches (e.g. AC -> Internet)
    function isCategoryMismatch(str1, str2) {
      const s1 = str1.toLowerCase();
      const s2 = str2.toLowerCase();

      const containsAny = (str, keywords) => keywords.some(kw => str.includes(kw));

      // 1. AC Keywords
      const acKws = ['ac', 'aircon', 'air-con', 'cooling', 'coolling'];
      const hasAc1 = containsAny(s1, acKws);
      const hasAc2 = containsAny(s2, acKws);
      if (hasAc1 !== hasAc2) return true;

      // 2. Internet/Wi-Fi Keywords
      const netKws = ['internet', 'wifi', 'wi-fi', 'network'];
      const hasNet1 = containsAny(s1, netKws);
      const hasNet2 = containsAny(s2, netKws);
      if (hasNet1 !== hasNet2) return true;

      // 3. TV Keywords
      const tvKws = ['tv', 'television'];
      const hasTv1 = containsAny(s1, tvKws);
      const hasTv2 = containsAny(s2, tvKws);
      if (hasTv1 !== hasTv2) return true;

      // 4. Fan Keywords
      const fanKws = ['fan'];
      const hasFan1 = containsAny(s1, fanKws);
      const hasFan2 = containsAny(s2, fanKws);
      if (hasFan1 !== hasFan2) return true;

      // 5. Telephone/Intercom Keywords
      const telKws = ['telephone', 'intercom', 'phone'];
      const hasTel1 = containsAny(s1, telKws);
      const hasTel2 = containsAny(s2, telKws);
      if (hasTel1 !== hasTel2) return true;

      // 6. Pest Keywords
      const pestKws = ['pest', 'insect', 'rodent', 'mosquito', 'bug'];
      const hasPest1 = containsAny(s1, pestKws);
      const hasPest2 = containsAny(s2, pestKws);
      if (hasPest1 !== hasPest2) return true;

      return false;
    }

    // Combined similarity engine
    function calculateSimilarity(str1, str2) {
      if (!str1 || !str2) return 0;
      if (isCategoryMismatch(str1, str2)) return 0;
      
      const s1 = str1.trim().toLowerCase();
      const s2 = str2.trim().toLowerCase();
      
      if (s1 === s2) return 1.0;
      
      const jw = getJaroWinkler(s1, s2);
      if (jw < 0.5) return jw;
      
      const lev = getLevenshteinSimilarity(s1, s2);
      return (jw * 0.75) + (lev * 0.25);
    }

    // Intelligent difference analyzer for audit reports
    function analyzeServiceDifference(original, standard) {
      if (!standard) return "New service not present in standard names";
      if (original === standard) return "None (Exact Match)";
      
      const originalLower = original.toLowerCase();
      const standardLower = standard.toLowerCase();
      
      const anomalies = [];
      
      // 1. Case Mismatch
      if (originalLower === standardLower) {
        return "Case / Capitalization mismatch only";
      }
      
      // 2. Space Anomalies
      const hasDoubleSpaceOrig = original.includes("  ");
      const hasDoubleSpaceStd = standard.includes("  ");
      const hasNbsOrig = original.includes(" ") || original.includes("&nbsp;");
      const hasNbsStd = standard.includes(" ") || standard.includes("&nbsp;");
      
      if (hasNbsStd && !hasNbsOrig) {
        anomalies.push("Missing required non-breaking space (\\u00a0)");
      }
      if (hasDoubleSpaceStd && !hasDoubleSpaceOrig) {
        anomalies.push("Missing required double spacing");
      }
      if (hasDoubleSpaceOrig && !hasDoubleSpaceStd) {
        anomalies.push("Extra double spacing present");
      }
      
      // 3. Typo / Spelling checks
      const checkTypo = (w1, w2, label) => {
        if (originalLower.includes(w1) && standardLower.includes(w2)) {
          anomalies.push(`Spelling typo in '${label}'`);
        }
      };
      
      checkTypo("assisstance", "assistance", "Assistance");
      checkTypo("assistance", "assisstance", "Assisstance (Standard Spelling error)");
      checkTypo("shiner", "show shiner", "Shoe vs Show (Standard Spelling error)");
      checkTypo("cooling", "coolling", "Cooling vs Coolling (Standard Spelling error)");
      
      // 4. Phrasing / Suffix differences
      const endInNeeded = originalLower.endsWith("needed") || originalLower.endsWith("need");
      const endInReq = standardLower.endsWith("required") || standardLower.endsWith("require");
      if (endInNeeded && endInReq) {
        anomalies.push("Phrasing suffix variant ('needed' vs 'required')");
      }
      
      const endInIssue = originalLower.endsWith("issue") || originalLower.endsWith("issues");
      const endInProblem = standardLower.endsWith("problem") || standardLower.endsWith("problems") || standardLower.endsWith("leakage") || standardLower.endsWith("leakages");
      if (endInIssue && endInProblem) {
        anomalies.push("Phrasing suffix variant ('issue' vs standard class)");
      }

      // 5. Fallback character differences
      if (anomalies.length === 0) {
        const diffLen = Math.abs(original.length - standard.length);
        if (diffLen > 0) {
          anomalies.push(`Minor spelling/phrasing mismatch (${diffLen} chars diff)`);
        } else {
          anomalies.push("Character/spelling substitution");
        }
      }
      
      return anomalies.join(", ");
    }


    // --- Main React Component ---
    const App = () => {
      const [jsonRawText, setJsonRawText] = useState("");
      const [jsonParsedData, setJsonParsedData] = useState(null);
      const [jsonCount, setJsonCount] = useState(0);
      const [jsonFileName, setJsonFileName] = useState("");
      const [jsonError, setJsonError] = useState("");
      
      const [fuzzyThreshold, setFuzzyThreshold] = useState(0.80);
      const [isMatching, setIsMatching] = useState(false);
      const [matchResults, setMatchResults] = useState(null);
      
      const [alertMsg, setAlertMsg] = useState({ type: '', text: '' });
      const [dragOverJson, setDragOverJson] = useState(false);

      // Search filters for Box 3 and Box 4
      const [existingSearchTerm, setExistingSearchTerm] = useState("");
      const [newSearchTerm, setNewSearchTerm] = useState("");
      
      // Checkbox selections for Box 3 (existing) and Box 4 (new/to add)
      const [selectedExisting, setSelectedExisting] = useState(new Set());
      const [selectedNew, setSelectedNew] = useState(new Set());
      const [maximizedBox, setMaximizedBox] = useState(null);
      const [activeTab, setActiveTab] = useState("dashboard");
      const [summarySearchTerm, setSummarySearchTerm] = useState("");
      const [summaryFilterStatus, setSummaryFilterStatus] = useState("all");

      
      const fileInputJsonRef = useRef(null);

      const showAlert = (type, text) => {
        setAlertMsg({ type, text });
        setTimeout(() => setAlertMsg({ type: '', text: '' }), 6000);
      };

      // Inline SVG Icons rendered natively. No Lucide side effects.

      // Parse JSON helper safely
      const parseJsonContent = (text) => {
        setJsonError("");
        if (!text.trim()) {
          setJsonParsedData(null);
          setJsonCount(0);
          return;
        }

        try {
          let parsed = null;
          const cleanText = text.trim();
          
          // 1. Try JSON Array format
          if (cleanText.startsWith('[') && cleanText.endsWith(']')) {
            try {
              parsed = JSON.parse(cleanText);
            } catch (e) {
              // Try replacing single quotes with double quotes
              try {
                const doubleQuotesText = cleanText.replace(/'/g, '"');
                parsed = JSON.parse(doubleQuotesText);
              } catch (e2) {
                // Manual extraction of items inside brackets
                const contentOnly = cleanText.slice(1, -1);
                // split by comma not inside quotes
                const items = contentOnly.split(/,(?=(?:(?:[^"]*"){2})*[^"]*$)/);
                parsed = items.map(item => {
                  return item.trim().replace(/^['"]|['"]$/g, '').trim();
                }).filter(Boolean);
              }
            }
          } 
          // 2. Try JSON Object / consecutive MongoDB NDJSON format
          else if (cleanText.includes('{') && cleanText.includes('}')) {
            const lines = cleanText.split(/\\n+/);
            const items = [];
            let successfullyParsedLines = 0;
            
            for (let i = 0; i < lines.length; i++) {
              const line = lines[i].trim();
              if (line) {
                try {
                  items.push(JSON.parse(line));
                  successfullyParsedLines++;
                } catch (e) {
                  // Fallback
                }
              }
            }

            if (successfullyParsedLines > 0) {
              parsed = items;
            } else {
              try {
                const wrapped = '[' + cleanText.replace(/}\\s*{/g, '},{') + ']';
                parsed = JSON.parse(wrapped);
              } catch (e3) {
                // If it fails, default to newline-separated strings
                parsed = cleanText.split(/\\n+/).map(s => s.trim()).filter(Boolean);
              }
            }
          }
          // 3. Simple list of service names (newline-separated or comma-separated raw strings)
          else {
            if (cleanText.includes('\\n')) {
              parsed = cleanText.split(/\\n+/).map(s => s.trim()).filter(Boolean);
            } else if (cleanText.includes(',')) {
              parsed = cleanText.split(',').map(s => s.trim()).filter(Boolean);
            } else {
              parsed = [cleanText];
            }
          }

          if (!Array.isArray(parsed)) {
            parsed = [parsed];
          }

          setJsonParsedData(parsed);
          setJsonCount(parsed.length);
          showAlert('success', `Parsed input successfully! Found ${parsed.length} service entries.`);
        } catch (err) {
          setJsonError(err.message);
          setJsonParsedData(null);
          setJsonCount(0);
        }
      };

      const handleJsonUpload = (e) => {
        const file = e.target.files[0];
        if (!file) return;
        setJsonFileName(file.name);

        const reader = new FileReader();
        reader.onload = (evt) => {
          setJsonRawText(evt.target.result);
          parseJsonContent(evt.target.result);
        };
        reader.readAsText(file);
      };

      const handleJsonTextareaChange = (e) => {
        const text = e.target.value;
        setJsonRawText(text);
        parseJsonContent(text);
      };

      // Reset App
      const handleReset = () => {
        setJsonRawText("");
        setJsonParsedData(null);
        setJsonCount(0);
        setJsonFileName("");
        setJsonError("");
        setMatchResults(null);
        setExistingSearchTerm("");
        setNewSearchTerm("");
        setSelectedExisting(new Set());
        setSelectedNew(new Set());
        setMaximizedBox(null);
        setActiveTab("dashboard");
        setSummarySearchTerm("");
        setSummaryFilterStatus("all");
        showAlert('info', 'Application state reset.');
      };

      // Matching and conversion trigger
      const runMatchingProcess = () => {
        if (!jsonParsedData || jsonParsedData.length === 0) {
          showAlert('warning', 'Please upload or paste a JSON services configuration first.');
          return;
        }

        setIsMatching(true);
        
        setTimeout(() => {
          try {
            // Pre-process lowercase standard list for exact mapping
            const standardServiceMap = {};
            STANDARD_SERVICES.forEach(s => {
              standardServiceMap[s.toLowerCase()] = s;
            });

            const results = jsonParsedData.map((item, index) => {
              let originalName = "";
              if (typeof item === 'string') {
                originalName = item.trim();
              } else if (item && typeof item === 'object') {
                originalName = String(item.service || "").trim();
              }
              
              if (!originalName) {
                return {
                  index,
                  originalName: "[EMPTY NAME]",
                  standardizedName: "[EMPTY NAME]",
                  originalItem: item,
                  matchScore: 0,
                  matchType: "NOMATCH",
                  isDuplicate: false
                };
              }

              const lowerOriginal = originalName.toLowerCase();

              // 1. Exact Match Check
              if (standardServiceMap[lowerOriginal]) {
                return {
                  index,
                  originalName,
                  standardizedName: standardServiceMap[lowerOriginal],
                  originalItem: item,
                  matchScore: 1.0,
                  matchType: "EXACT",
                  isDuplicate: false
                };
              }

              // 2. Fuzzy Matching Check against hardcoded array
              let bestMatchName = "";
              let maxScore = 0;

              for (const stdName of STANDARD_SERVICES) {
                const score = calculateSimilarity(originalName, stdName);
                if (score > maxScore) {
                  maxScore = score;
                  bestMatchName = stdName;
                }
              }

              const isFuzzyMatch = maxScore >= fuzzyThreshold;

              return {
                index,
                originalName,
                standardizedName: isFuzzyMatch ? bestMatchName : originalName,
                originalItem: item,
                matchScore: parseFloat(maxScore.toFixed(4)),
                matchType: isFuzzyMatch ? "FUZZY" : "NOMATCH",
                isDuplicate: false
              };
            });

            // 3. Mark duplicate standard target mappings
            const mappedStandardCounts = {};
            results.forEach(res => {
              if (res.matchType !== "NOMATCH") {
                const stdLower = res.standardizedName.toLowerCase();
                mappedStandardCounts[stdLower] = (mappedStandardCounts[stdLower] || 0) + 1;
              }
            });

            results.forEach(res => {
              if (res.matchType !== "NOMATCH") {
                const stdLower = res.standardizedName.toLowerCase();
                if (mappedStandardCounts[stdLower] > 1) {
                  res.isDuplicate = true;
                }
              }
            });

            setMatchResults(results);
            
            // Auto-check all standard-matched existing services by default
            const matchedNames = new Set();
            results.forEach(res => {
              if (res.matchType !== "NOMATCH") {
                matchedNames.add(res.standardizedName);
              }
            });
            setSelectedExisting(matchedNames);
            setSelectedNew(new Set()); // Start with none of the missing ones checked

            setIsMatching(false);
            showAlert('success', `Standardization completed! Matches evaluated against 496 standard services.`);
          } catch (e) {
            setIsMatching(false);
            showAlert('error', `Matching Process Error: ${e.message}`);
          }
        }, 200);
      };

      // --- Drag and Drop JSON ---
      const handleJsonDragOver = (e) => {
        e.preventDefault();
        setDragOverJson(true);
      };
      
      const handleJsonDragLeave = () => {
        setDragOverJson(false);
      };

      const handleJsonDrop = (e) => {
        e.preventDefault();
        setDragOverJson(false);
        const file = e.dataTransfer.files[0];
        if (file) {
          setJsonFileName(file.name);
          const reader = new FileReader();
          reader.onload = (evt) => {
            setJsonRawText(evt.target.result);
            parseJsonContent(evt.target.result);
          };
          reader.readAsText(file);
        }
      };

      // --- Exports ---
      const downloadConvertedJson = () => {
        if (!matchResults) return;

        const convertedData = matchResults.map(res => {
          if (typeof res.originalItem === 'string') {
            return res.standardizedName;
          } else if (res.originalItem && typeof res.originalItem === 'object') {
            const newItem = { ...res.originalItem };
            newItem.service = res.standardizedName;
            return newItem;
          } else {
            return { service: res.standardizedName };
          }
        });

        const isOriginalNdjson = !jsonRawText.trim().startsWith('[');
        const outText = isOriginalNdjson 
          ? convertedData.map(item => JSON.stringify(item)).join('\\n')
          : JSON.stringify(convertedData, null, 2);

        const blob = new Blob([outText], { "type": "application/json" });
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;

        let siteId = "kanha";
        try {
          const firstObj = convertedData[0];
          if (firstObj && firstObj.siteId) {
            siteId = firstObj.siteId;
          }
        } catch(e) {}

        a.download = `${siteId}_standardized_services.json`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(url);
        showAlert('success', 'Standardized JSON downloaded!');
      };

      const copyConvertedJsonToClipboard = () => {
        if (!matchResults) return;

        const convertedData = matchResults.map(res => {
          if (typeof res.originalItem === 'string') {
            return res.standardizedName;
          } else if (res.originalItem && typeof res.originalItem === 'object') {
            const newItem = { ...res.originalItem };
            newItem.service = res.standardizedName;
            return newItem;
          } else {
            return { service: res.standardizedName };
          }
        });

        const isOriginalNdjson = !jsonRawText.trim().startsWith('[');
        const outText = isOriginalNdjson 
          ? convertedData.map(item => JSON.stringify(item)).join('\\n')
          : JSON.stringify(convertedData, null, 2);

        navigator.clipboard.writeText(outText);
        showAlert('success', 'Standardized JSON copied to clipboard!');
      };

      const handleLoadDemoFiles = () => {
        const demoJson = `{
    "_id": "6847fbef539aa1baf5072f8a",
    "service": "AC coolling issues",
    "type": "COMPLAINT",
    "priority": 5,
    "sla": 20,
    "department": "ENGINEERING",
    "companyId": "66fa6fd6b0db6056b32c0447",
    "siteId": "6847b8d2b0db601cb66275cf"
}
{
    "_id": "6847fbef539aa1baf5072f8b",
    "service": "Ac Operating Assistance",
    "type": "REQUEST",
    "priority": 5,
    "sla": 10,
    "department": "ENGINEERING",
    "companyId": "66fa6fd6b0db6056b32c0447",
    "siteId": "6847b8d2b0db601cb66275cf"
}
{
    "_id": "6847fbef539aa1baf5072f8c",
    "service": "TV Assistance Required",
    "type": "REQUEST",
    "priority": 5,
    "sla": 20,
    "department": "ENGINEERING",
    "companyId": "66fa6fd6b0db6056b32c0447",
    "siteId": "6847b8d2b0db601cb66275cf"
}
{
    "_id": "6847fbef539aa1baf5072f8d",
    "service": "Door, Lock And Handle Issue",
    "type": "COMPLAINT",
    "priority": 5,
    "sla": 20,
    "department": "ENGINEERING",
    "companyId": "66fa6fd6b0db6056b32c0447",
    "siteId": "6847b8d2b0db601cb66275cf"
}
{
    "_id": "6847fbef539aa1baf5072f8e",
    "service": "Shower Maintenance Needed",
    "type": "REQUEST",
    "priority": 5,
    "sla": 15,
    "department": "ENGINEERING",
    "companyId": "66fa6fd6b0db6056b32c0447",
    "siteId": "6847b8d2b0db601cb66275cf"
}
{
    "_id": "6847fbef539aa1baf5072f8f",
    "service": "Kitchen Tap is Loose",
    "type": "COMPLAINT",
    "priority": 5,
    "sla": 10,
    "department": "ENGINEERING",
    "companyId": "66fa6fd6b0db6056b32c0447",
    "siteId": "6847b8d2b0db601cb66275cf"
}
{
    "_id": "6847fbef539aa1baf5072f90",
    "service": "New Unheard Hotel Service",
    "type": "COMPLAINT",
    "priority": 5,
    "sla": 30,
    "department": "HOUSEKEEPING",
    "companyId": "66fa6fd6b0db6056b32c0447",
    "siteId": "6847b8d2b0db601cb66275cf"
}`;
        setJsonRawText(demoJson);
        parseJsonContent(demoJson);
        setJsonFileName("samplekanhaservices.json (Demo Cache)");
      };

      const handleLoadDemoArray = () => {
        const demoArray = `[
  "AC coolling issues",
  "Ac Operating Assistance",
  "TV Assistance Required",
  "Door, Lock And Handle Issue",
  "Shower Maintenance Needed",
  "Kitchen Tap is Loose",
  "New Unheard Hotel Service"
]`;
        setJsonRawText(demoArray);
        parseJsonContent(demoArray);
        setJsonFileName("sample_services_array.json (Demo Cache)");
      };

      // --- Split results for Box 3 and Box 4 ---
      
      // Box 3: Existing Services (Exact & Fuzzy matches >= threshold)
      const existingServicesList = useMemo(() => {
        if (!matchResults) return [];
        return matchResults.filter(res => res.matchType !== "NOMATCH");
      }, [matchResults]);

      // Box 4: Services to be Added (Standard services from 496 list NOT present in pasted JSON)
      const missingStandardServices = useMemo(() => {
        if (!matchResults) return [];
        const matchedStandardSet = new Set();
        matchResults.forEach(res => {
          if (res.matchType !== "NOMATCH") {
            matchedStandardSet.add(res.standardizedName.toLowerCase());
          }
        });
        return STANDARD_SERVICES.filter(stdService => {
          return !matchedStandardSet.has(stdService.toLowerCase());
        });
      }, [matchResults]);

      // Toggles & Selection Handlers
      const toggleExisting = (name) => {
        const next = new Set(selectedExisting);
        if (next.has(name)) {
          next.delete(name);
        } else {
          next.add(name);
        }
        setSelectedExisting(next);
      };

      const toggleNew = (name) => {
        const next = new Set(selectedNew);
        if (next.has(name)) {
          next.delete(name);
        } else {
          next.add(name);
        }
        setSelectedNew(next);
      };

      const selectAllExisting = () => {
        const allNames = existingServicesList.map(res => res.standardizedName);
        setSelectedExisting(new Set(allNames));
      };

      const deselectAllExisting = () => {
        setSelectedExisting(new Set());
      };

      const selectAllNew = () => {
        setSelectedNew(new Set(missingStandardServices));
      };

      const deselectAllNew = () => {
        setSelectedNew(new Set());
      };

      // Box 5: Combined services list (checked existing + checked new)
      const combinedServicesList = useMemo(() => {
        const union = new Set();
        selectedExisting.forEach(name => union.add(name));
        selectedNew.forEach(name => union.add(name));
        return Array.from(union).sort();
      }, [selectedExisting, selectedNew]);


      // --- Filtered lists for Box 3 and Box 4 search inputs ---
      const filteredExistingServices = useMemo(() => {
        return existingServicesList.filter(res => 
          res.originalName.toLowerCase().includes(existingSearchTerm.toLowerCase()) ||
          res.standardizedName.toLowerCase().includes(existingSearchTerm.toLowerCase())
        );
      }, [existingServicesList, existingSearchTerm]);

      const filteredNewServices = useMemo(() => {
        return missingStandardServices.filter(stdService => 
          stdService.toLowerCase().includes(newSearchTerm.toLowerCase())
        );
      }, [missingStandardServices, newSearchTerm]);

      // Comprehensive Audit and Difference analysis list
      const auditReportList = useMemo(() => {
        if (!matchResults) return [];
        
        // 1. Audit reports for pasted active database services
        const pastedAudits = matchResults.map(res => {
          const original = res.originalName;
          const standard = res.matchType !== "NOMATCH" ? res.standardizedName : "";
          const diff = analyzeServiceDifference(original, standard);
          
          let action = "Needs Database Addition";
          let actionClass = "bg-rose-500/15 text-rose-400 border-rose-500/20";
          if (res.matchType === "EXACT") {
            if (original === standard) {
              action = "Perfect Match";
              actionClass = "bg-emerald-500/15 text-emerald-400 border-emerald-500/20";
            } else {
              action = "Casing Corrected";
              actionClass = "bg-teal-500/15 text-teal-400 border-teal-500/20";
            }
          } else if (res.matchType === "FUZZY") {
            action = "Fuzzy Standardized";
            actionClass = "bg-blue-500/15 text-blue-400 border-blue-500/20";
          }
          
          return {
            source: "Pasted Database Input",
            originalName: original,
            standardName: res.matchType !== "NOMATCH" ? standard : "None (Unmatched)",
            matchType: res.matchType,
            matchScore: res.matchScore,
            verdict: diff,
            action: action,
            actionClass: actionClass,
            isDuplicate: res.isDuplicate
          };
        });

        // 2. Audit reports for standard services missing from active database
        const missingAudits = missingStandardServices.map(stdName => {
          return {
            source: "Missing Standard Service",
            originalName: "None (Missing in pasted input)",
            standardName: stdName,
            matchType: "MISSING",
            matchScore: 0.0,
            verdict: "Standard service missing in your active database configuration",
            action: "Requires Software Creation",
            actionClass: "bg-amber-500/15 text-amber-400 border-amber-500/20",
            isDuplicate: false
          };
        });

        return [...pastedAudits, ...missingAudits];
      }, [matchResults, missingStandardServices]);

      // Filtered audit list for the search and status filters on the Summary tab
      const filteredAuditReport = useMemo(() => {
        return auditReportList.filter(item => {
          // Status filter
          if (summaryFilterStatus === "corrected") {
            if (item.action !== "Casing Corrected" && item.action !== "Fuzzy Standardized") return false;
          } else if (summaryFilterStatus === "exact") {
            if (item.action !== "Perfect Match") return false;
          } else if (summaryFilterStatus === "new") {
            if (item.action !== "Needs Database Addition" && item.action !== "Requires Software Creation") return false;
          }
          
          // Search term filter
          const term = summarySearchTerm.toLowerCase().trim();
          if (!term) return true;
          return (
            item.originalName.toLowerCase().includes(term) ||
            item.standardName.toLowerCase().includes(term) ||
            item.verdict.toLowerCase().includes(term) ||
            item.action.toLowerCase().includes(term)
          );
        });
      }, [auditReportList, summarySearchTerm, summaryFilterStatus]);

      // Metrics
      const metrics = useMemo(() => {
        if (!matchResults) return { total: 0, existing: 0, new: 0, duplicates: 0 };
        const existing = existingServicesList.length;
        const newCount = missingStandardServices.length;
        
        let duplicates = 0;
        matchResults.forEach(res => {
          if (res.isDuplicate) duplicates++;
        });

        return {
          total: matchResults.length,
          existing,
          new: newCount,
          duplicates
        };
      }, [matchResults, existingServicesList, missingStandardServices]);

      // Generate MongoDB Update Query for renaming fuzzy matches
      const mongoUpdateQuery = useMemo(() => {
        if (!matchResults) return "";
        
        const itemsToRename = matchResults.filter(res => 
          res.matchType === "FUZZY" && res.originalName.toLowerCase() !== res.standardizedName.toLowerCase()
        );
        
        if (itemsToRename.length === 0) {
          return `// All active services are already perfectly standardized!\n// No updates needed.`;
        }

        // Deduplicate renames by unique originalName (case-insensitive) to prevent duplicate branches in $switch
        const uniqueRenames = [];
        const seenOriginals = new Set();
        for (const res of itemsToRename) {
          const lowerOrig = res.originalName.toLowerCase();
          if (!seenOriginals.has(lowerOrig)) {
            seenOriginals.add(lowerOrig);
            uniqueRenames.push(res);
          }
        }

        let siteId = "YOUR_SITE_ID";
        for (const res of matchResults) {
          if (res.originalItem && res.originalItem.siteId) {
            siteId = res.originalItem.siteId;
            break;
          }
        }

        const isHex24 = /^[0-9a-fA-F]{24}$/.test(siteId);
        const siteIdFilter = isHex24 
          ? `siteId: { $in: ["${siteId}", ObjectId("${siteId}")] }`
          : `siteId: "${siteId}"`;

        const originalNamesIn = uniqueRenames.map(res => `"${res.originalName.replace(/"/g, '\\"')}"`);
        
        const branches = uniqueRenames.map(res => {
          const escOriginal = res.originalName.replace(/"/g, '\\"');
          const escStd = res.standardizedName.replace(/"/g, '\\"');
          return `              { case: { $eq: ["$service", "${escOriginal}"] }, then: "${escStd}" }`;
        });

        return `db.getCollection("work_order_service_preference").updateMany(\n  { \n    ${siteIdFilter}, \n    service: { $in: [\n      ${originalNamesIn.join(",\\n      ")}\n    ] } \n  },\n  [\n    {\n      $set: {\n        service: {\n          $switch: {\n            branches: [\n${branches.join(",\\n")}\n            ],\n            default: "$service"\n          }\n        }\n      }\n    }\n  ]\n);`;
      }, [matchResults]);


      return (
        <div className="flex flex-col min-h-screen">
          
          {/* Header */}
          <header className="glass-panel sticky top-0 z-40 border-b border-white/5 py-4 px-6 md:px-12 flex flex-col md:flex-row md:items-center justify-between gap-4">
            <div className="flex items-center space-x-3">
              <div className="bg-gradient-to-tr from-brand-600 to-emerald-400 p-2.5 rounded-xl shadow-[0_0_15px_rgba(20,184,166,0.3)]">
                <Icon name="check-square" className="text-white w-6 h-6" />
              </div>
              <div>
                <h1 className="text-2xl md:text-3xl font-display font-extrabold tracking-tight bg-clip-text text-transparent bg-gradient-to-r from-teal-400 via-emerald-300 to-blue-400">
                  HotelOps Service Standardizer
                </h1>
                <p className="text-xs md:text-sm text-slate-400 font-sans">Convert, verify, and filter database service configurations using 496 hardcoded standard service names</p>
              </div>
            </div>
            
            <div className="flex items-center space-x-3">
              <button 
                onClick={handleLoadDemoFiles}
                className="px-3.5 py-1.5 rounded-lg border border-slate-700 text-slate-300 bg-dark-800/50 hover:bg-dark-700 text-xs font-semibold flex items-center gap-1.5 transition-all shadow-md"
              >
                <Icon name="database" className="w-3.5 h-3.5" />
                Load Sample JSON
              </button>

              <button 
                onClick={handleLoadDemoArray}
                className="px-3.5 py-1.5 rounded-lg border border-slate-700 text-slate-300 bg-dark-800/50 hover:bg-dark-700 text-xs font-semibold flex items-center gap-1.5 transition-all shadow-md"
              >
                <Icon name="database" className="w-3.5 h-3.5" />
                Load Sample Array
              </button>
              
              <button 
                onClick={handleReset}
                className="px-3 py-1.5 rounded-lg border border-rose-900/30 text-rose-400 bg-rose-950/10 hover:bg-rose-900/20 text-xs font-semibold flex items-center gap-1.5 transition-all shadow-md"
              >
                <Icon name="rotate-ccw" className="w-3.5 h-3.5" />
                Reset App
              </button>
            </div>
          </header>

          {/* Main Body */}
          <main className="flex-grow p-6 md:p-8 max-w-[1850px] mx-auto w-full flex flex-col gap-6 animate-slide-up">
            
            {/* Premium Tab Navigation selector */}
            <div className="flex items-center space-x-2 border-b border-white/5 pb-2">
              <button 
                onClick={() => setActiveTab("dashboard")}
                className={`flex items-center gap-2 px-5 py-2.5 rounded-xl text-sm font-semibold transition-all ${
                  activeTab === "dashboard" 
                    ? "bg-gradient-to-tr from-brand-600 to-emerald-500 text-white shadow-md shadow-brand-500/10" 
                    : "text-slate-400 hover:text-white hover:bg-white/5"
                }`}
              >
                <Icon name="sliders" className="w-4 h-4" />
                Active Match Dashboard
              </button>
              
              <button 
                onClick={() => setActiveTab("summary")}
                className={`flex items-center gap-2 px-5 py-2.5 rounded-xl text-sm font-semibold transition-all ${
                  activeTab === "summary" 
                    ? "bg-gradient-to-tr from-brand-600 to-emerald-500 text-white shadow-md shadow-brand-500/10" 
                    : "text-slate-400 hover:text-white hover:bg-white/5"
                }`}
              >
                <Icon name="check-square" className="w-4 h-4" />
                Standardization Summary & Audit
                {matchResults && (
                  <span className="text-[10px] bg-white/10 px-2 py-0.5 rounded-full font-mono ml-1.5">
                    {auditReportList.length}
                  </span>
                )}
              </button>
            </div>

            {/* Alert bar */}
            {alertMsg.text && (
              <div className={`p-4 rounded-xl flex items-center justify-between shadow-xl transition-all border ${
                alertMsg.type === 'error' ? 'bg-red-500/10 border-red-500/20 text-red-300' : 
                alertMsg.type === 'warning' ? 'bg-amber-500/10 border-amber-500/20 text-amber-300' :
                alertMsg.type === 'info' ? 'bg-blue-500/10 border-blue-500/20 text-blue-300' :
                'bg-brand-500/10 border-brand-500/20 text-brand-300'
              }`}>
                <div className="flex items-center">
                  <Icon name={
                    alertMsg.type === 'error' ? 'alert-triangle' : 
                    alertMsg.type === 'warning' ? 'alert-circle' :
                    alertMsg.type === 'info' ? 'info' :
                    'check-circle'
                  } className="w-5 h-5 mr-3 flex-shrink-0" />
                  <span className="text-sm font-medium">{alertMsg.text}</span>
                </div>
                <button onClick={() => setAlertMsg({ type: '', text: '' })} className="hover:opacity-75 pl-3">
                  <Icon name="x" className="w-4 h-4" />
                </button>
              </div>
            )}

            {activeTab === "dashboard" && (
              <>
                {/* Glowing warning banner for 200+ matched services */}
                {matchResults && (metrics.existing >= 200) && (
              <div className="glass-panel p-6 rounded-2xl border-emerald-500/20 bg-emerald-950/15 shadow-2xl flex flex-col md:flex-row items-start md:items-center justify-between gap-6 animate-slide-up">
                <div className="flex items-center gap-4">
                  <div className="bg-emerald-500/15 p-3 rounded-full border border-emerald-500/30 text-emerald-400 shadow-[0_0_15px_rgba(16,185,129,0.25)]">
                    <Icon name="shield-check" className="w-8 h-8" />
                  </div>
                  <div>
                    <h4 className="text-lg font-display font-bold text-emerald-400">High-Volume Master Match Detected (&ge; 200 Existing Services)</h4>
                    <p className="text-xs text-slate-400 mt-1 max-w-2xl">
                      More than 200 services from your JSON file already exist in the system master list ({metrics.existing} existing services matched). 
                      We have successfully verified these entries. Below, you can see the {metrics.new} non-existing services that need to be created.
                    </p>
                  </div>
                </div>
                <div className="flex-shrink-0 flex gap-3">
                  <span className="px-4 py-2 rounded-xl bg-emerald-950/60 border border-emerald-800/30 text-emerald-400 text-xs font-bold font-mono">
                    Already Existing: {metrics.existing}
                  </span>
                  <span className="px-4 py-2 rounded-xl bg-rose-950/60 border border-rose-800/30 text-rose-400 text-xs font-bold font-mono">
                    Needs Creation: {metrics.new}
                  </span>
                </div>
              </div>
            )}

            {/* Top Slim Controls Header */}
            <section className="glass-panel p-4 rounded-xl flex flex-col md:flex-row md:items-center justify-between gap-6 shadow-lg border border-white/5">
              <div className="flex items-center gap-2">
                <Icon name="sliders" className="w-4 h-4 text-teal-400" />
                <span className="text-xs font-semibold text-slate-400 uppercase tracking-wider">Similarity Matching Threshold:</span>
                <span className="text-teal-400 text-sm font-mono font-bold bg-teal-950/40 px-2 py-0.5 border border-teal-800/30 rounded">{fuzzyThreshold}</span>
                <input 
                  type="range" 
                  min="0.50" 
                  max="1.00" 
                  step="0.05" 
                  value={fuzzyThreshold} 
                  onChange={(e) => setFuzzyThreshold(parseFloat(e.target.value))}
                  className="w-44 h-1.5 bg-slate-800 rounded-lg appearance-none cursor-pointer accent-teal-400 ml-4"
                />
              </div>

              <div className="flex items-center gap-4">
                {matchResults && (
                  <div className="flex space-x-2 text-xs font-mono">
                    <span className="text-slate-400">Total: <strong className="text-white">{metrics.total}</strong></span>
                    <span className="text-slate-600">|</span>
                    <span className="text-emerald-400">Existing: <strong>{metrics.existing}</strong></span>
                    <span className="text-slate-600">|</span>
                    <span className="text-rose-400">New / To Add: <strong>{metrics.new}</strong></span>
                  </div>
                )}
                
                <button 
                  onClick={runMatchingProcess}
                  disabled={isMatching || jsonParsedData === null}
                  className="bg-gradient-to-r from-teal-500 to-emerald-500 hover:from-teal-400 hover:to-emerald-400 text-white font-display font-semibold px-6 py-2.5 rounded-lg shadow-md shadow-teal-500/10 transition-all flex items-center gap-2 disabled:opacity-40 disabled:cursor-not-allowed text-sm"
                >
                  {isMatching ? (
                    <>
                      <div className="w-4 h-4 border-2 border-white border-t-transparent rounded-full animate-spin"></div>
                      Standardizing...
                    </>
                  ) : (
                    <>
                      <Icon name="play" className="w-4 h-4 fill-current" />
                      Standardize Service Names
                    </>
                  )}
                </button>
              </div>
            </section>

            {/* --- The Four Boxes Layout --- */}
            <section className="grid grid-cols-1 lg:grid-cols-2 gap-8 flex-grow">
              
              {/* === BOX 1 (Top Left): Input JSON Paste Space === */}
              <div className="glass-panel p-5 rounded-2xl flex flex-col gap-3 min-h-[420px]">
                <div className="flex justify-between items-center border-b border-white/5 pb-3">
                  <h3 className="text-md font-display font-bold text-slate-200 flex items-center gap-2">
                    <span className="w-4 h-4 rounded-lg bg-teal-500/20 text-teal-400 flex items-center justify-center font-sans text-xs">1</span>
                    JSON Database Services Input
                  </h3>
                  <div className="flex items-center space-x-3">
                    {jsonFileName && (
                      <span className="text-[10px] text-teal-400 bg-teal-950/40 border border-teal-800/30 px-2 py-0.5 rounded font-mono truncate max-w-[120px]" title={jsonFileName}>
                        {jsonFileName}
                      </span>
                    )}
                    <span className="text-[10px] font-bold px-2 py-1 rounded bg-slate-900 border border-white/5 text-slate-400 font-mono">
                      Services: <strong className="text-teal-400">{jsonCount}</strong>
                    </span>
                    <button 
                      onClick={() => setMaximizedBox('box1')}
                      className="text-slate-400 hover:text-white p-1 rounded hover:bg-white/5 transition-colors"
                      title="Expand to Full Screen"
                    >
                      <Icon name="maximize" className="w-4 h-4" />
                    </button>
                  </div>
                </div>

                {/* Upload drag zone */}
                <div 
                  onDragOver={handleJsonDragOver}
                  onDragLeave={handleJsonDragLeave}
                  onDrop={handleJsonDrop}
                  className={`border border-dashed border-slate-800 rounded-xl py-3 flex flex-col items-center justify-center text-center cursor-pointer transition-all duration-200 ${dragOverJson ? 'dropzone-active' : 'hover:border-slate-700 hover:bg-slate-800/5'}`}
                  onClick={() => fileInputJsonRef.current.click()}
                >
                  <input 
                    type="file" 
                    ref={fileInputJsonRef}
                    className="hidden" 
                    accept=".json,application/json" 
                    onChange={handleJsonUpload}
                  />
                  <p className="text-[10px] font-semibold text-slate-400 flex items-center gap-1.5">
                    <Icon name="file-json" className="w-4 h-4 text-teal-400" />
                    Drag & Drop JSON file or click to browse
                  </p>
                </div>

                <div className="flex-grow flex flex-col">
                  <textarea 
                    value={jsonRawText}
                    onChange={handleJsonTextareaChange}
                    className={`glass-input font-mono text-[11px] p-3 rounded-xl flex-grow resize-none shadow-inner w-full h-[220px] ${jsonError ? 'border-rose-500/40 focus:border-rose-500' : ''}`}
                    placeholder={`Paste database JSON configurations here. Handles standard arrays and consecutive MongoDB lines:\n{\n    "service": "AC Maintenance Required",\n    "type": "COMPLAINT",\n    "department": "ENGINEERING"\n}\n{\n    "service": "TV Assistance Required",\n    "type": "REQUEST"\n}`}
                  />
                  {jsonError && (
                    <div className="text-rose-400 text-[10px] font-mono mt-1.5 border border-rose-900/30 p-2 rounded bg-rose-950/10 flex items-start gap-1">
                      <Icon name="alert-circle" className="w-3.5 h-3.5 flex-shrink-0 mt-0.5" />
                      <span><strong>Format Alert:</strong> {jsonError}</span>
                    </div>
                  )}
                </div>
              </div>

              {/* === BOX 2 (Top Right): Converted Standardized Output JSON === */}
              <div className="glass-panel p-5 rounded-2xl flex flex-col gap-3 min-h-[420px]">
                <div className="flex justify-between items-center border-b border-white/5 pb-3">
                  <h3 className="text-md font-display font-bold text-slate-200 flex items-center gap-2">
                    <span className="w-4 h-4 rounded-lg bg-blue-500/20 text-blue-400 flex items-center justify-center font-sans text-xs">2</span>
                    Standardized JSON Output
                  </h3>
                  <div className="flex items-center space-x-2">
                    {matchResults && (
                      <div className="flex items-center space-x-1">
                        <button 
                          onClick={copyConvertedJsonToClipboard}
                          className="bg-dark-800 hover:bg-dark-700 text-slate-300 px-2.5 py-1 rounded border border-slate-800 hover:border-slate-700 text-[10px] font-semibold flex items-center gap-1 transition-all"
                        >
                          <Icon name="copy" className="w-3 h-3" /> Copy
                        </button>
                        <button 
                          onClick={downloadConvertedJson}
                          className="bg-teal-600 hover:bg-teal-500 text-white px-2.5 py-1 rounded border border-teal-500/50 text-[10px] font-semibold flex items-center gap-1 transition-all"
                        >
                          <Icon name="download" className="w-3 h-3" /> Download
                        </button>
                      </div>
                    )}
                    <button 
                      onClick={() => setMaximizedBox('box2')}
                      className="text-slate-400 hover:text-white p-1 rounded hover:bg-white/5 transition-colors ml-1"
                      title="Expand to Full Screen"
                    >
                      <Icon name="maximize" className="w-4 h-4" />
                    </button>
                  </div>
                </div>

                <div className="flex-grow bg-dark-950/60 p-4 border border-white/5 rounded-xl overflow-y-auto max-h-[290px] min-h-[250px] relative">
                  {matchResults ? (
                    <pre className="font-mono text-[11px] text-emerald-300 whitespace-pre-wrap select-all">
                      {(() => {
                        const convertedData = matchResults.map(res => {
                          if (typeof res.originalItem === 'string') {
                            return res.standardizedName;
                          } else if (res.originalItem && typeof res.originalItem === 'object') {
                            const newItem = { ...res.originalItem };
                            newItem.service = res.standardizedName;
                            return newItem;
                          } else {
                            return { service: res.standardizedName };
                          }
                        });

                        const isOriginalNdjson = !jsonRawText.trim().startsWith('[');
                        return isOriginalNdjson 
                          ? convertedData.map(item => JSON.stringify(item)).join('\\n')
                          : JSON.stringify(convertedData, null, 2);
                      })()}
                    </pre>
                  ) : (
                    <div className="absolute inset-0 flex flex-col items-center justify-center text-center p-6 text-slate-500 text-xs italic">
                      <Icon name="file-json" className="w-8 h-8 mb-2 opacity-30" />
                      Pasted JSON converted standard services will appear here after clicking "Standardize Service Names" above.
                    </div>
                  )}
                </div>
              </div>

              {/* === BOX 3 (Bottom Left): Converted Already Existing Services === */}
              <div className="glass-panel p-5 rounded-2xl flex flex-col gap-3 min-h-[460px]">
                <div className="flex justify-between items-center border-b border-white/5 pb-3">
                  <h3 className="text-md font-display font-bold text-slate-200 flex items-center gap-2">
                    <span className="w-4 h-4 rounded-lg bg-emerald-500/20 text-emerald-400 flex items-center justify-center font-sans text-xs">3</span>
                    Already Existing Services
                  </h3>
                  <div className="flex items-center space-x-2">
                    {matchResults && (
                      <span className="text-[10px] font-bold px-2 py-0.5 rounded bg-emerald-950/40 border border-emerald-800/30 text-emerald-400">
                        Already Standard: {metrics.existing}
                      </span>
                    )}
                    <button 
                      onClick={() => setMaximizedBox('box3')}
                      className="text-slate-400 hover:text-white p-1 rounded hover:bg-white/5 transition-colors"
                      title="Expand to Full Screen"
                    >
                      <Icon name="maximize" className="w-4 h-4" />
                    </button>
                  </div>
                </div>

                {/* Box 3 search filter & Select All controls */}
                {matchResults && (
                  <div className="flex flex-col gap-2">
                    <div className="flex justify-between items-center text-[10px]">
                      <span className="text-slate-400">Check off services already in the database:</span>
                      <div className="flex gap-2">
                        <button onClick={selectAllExisting} className="text-teal-400 hover:text-teal-300 font-bold">Check All</button>
                        <span className="text-slate-700">|</span>
                        <button onClick={deselectAllExisting} className="text-rose-400 hover:text-rose-300 font-bold">Uncheck All</button>
                      </div>
                    </div>
                    <div className="relative">
                      <span className="absolute inset-y-0 left-0 pl-3 flex items-center pointer-events-none text-slate-500">
                        <Icon name="search" className="w-3.5 h-3.5" />
                      </span>
                      <input 
                        type="text" 
                        placeholder="Search existing services list..." 
                        value={existingSearchTerm}
                        onChange={(e) => setExistingSearchTerm(e.target.value)}
                        className="glass-input text-[11px] pl-9 pr-4 py-1.5 rounded-lg w-full bg-dark-950"
                      />
                    </div>
                  </div>
                )}

                <div className="flex-grow overflow-y-auto border border-white/5 rounded-xl bg-dark-950/40 p-2 max-h-[310px] min-h-[200px] relative">
                  {matchResults ? (
                    filteredExistingServices.length > 0 ? (
                      <div className="flex flex-col gap-1.5">
                        {filteredExistingServices.map((res, idx) => (
                          <div key={idx} className="p-2.5 rounded bg-dark-900/50 border border-white/[0.02] flex gap-2.5 items-start text-xs hover:border-white/5 transition-all">
                            <input 
                              type="checkbox"
                              checked={selectedExisting.has(res.standardizedName)}
                              onChange={() => toggleExisting(res.standardizedName)}
                              className="w-3.5 h-3.5 mt-0.5 rounded border-slate-700 bg-slate-900 text-teal-500 focus:ring-teal-500 focus:ring-offset-dark-950 cursor-pointer accent-teal-500 flex-shrink-0"
                            />
                            <div className="flex-grow flex flex-col gap-1 min-w-0">
                              <div className="flex items-center justify-between font-semibold">
                                <span className="text-slate-200 truncate" title="Original pasted name">{res.originalName}</span>
                                <span className="text-emerald-400 font-mono text-[9px] font-bold px-1 py-0.5 rounded bg-emerald-950/30 border border-emerald-800/20 ml-2" title="Similarity Score">
                                  {res.matchScore === 1.0 ? "Exact" : res.matchScore}
                                </span>
                              </div>
                              <div className="text-[10px] text-slate-500 flex items-center gap-1 mt-0.5">
                                <Icon name="check-square" className="w-3 h-3 text-teal-400 flex-shrink-0" />
                                <span className="text-slate-400 font-bold">Standard Name:</span>
                                <span className="text-teal-300 font-mono truncate">{res.standardizedName}</span>
                              </div>
                              {res.isDuplicate && (
                                <div className="text-[9px] text-orange-400 font-semibold mt-0.5 flex items-center gap-1">
                                  <Icon name="alert-triangle" className="w-2.5 h-2.5" />
                                  Duplicate map detected
                                </div>
                              )}
                            </div>
                          </div>
                        ))}
                      </div>
                    ) : (
                      <div className="absolute inset-0 flex items-center justify-center text-center p-6 text-slate-500 text-xs italic">
                        No matching existing standard services.
                      </div>
                    )
                  ) : (
                    <div className="absolute inset-0 flex flex-col items-center justify-center text-center p-6 text-slate-500 text-xs italic">
                      <Icon name="shield-check" className="w-8 h-8 mb-2 opacity-30" />
                      Standard matches (exact & fuzzy) will appear here after clicking "Standardize".
                    </div>
                  )}
                </div>
              </div>

              {/* === BOX 4 (Bottom Right): Services to be Added (Unmatched) === */}
              <div className="glass-panel p-5 rounded-2xl flex flex-col gap-3 min-h-[460px]">
                <div className="flex justify-between items-center border-b border-white/5 pb-3">
                  <h3 className="text-md font-display font-bold text-slate-200 flex items-center gap-2">
                    <span className="w-4 h-4 rounded-lg bg-rose-500/20 text-rose-400 flex items-center justify-center font-sans text-xs">4</span>
                    Services to be Added in Software (New)
                  </h3>
                  <div className="flex items-center space-x-2">
                    {matchResults && (
                      <span className="text-[10px] font-bold px-2 py-0.5 rounded bg-rose-950/40 border border-rose-800/30 text-rose-400 animate-pulse-subtle">
                        Needs Creation: {metrics.new}
                      </span>
                    )}
                    <button 
                      onClick={() => setMaximizedBox('box4')}
                      className="text-slate-400 hover:text-white p-1 rounded hover:bg-white/5 transition-colors"
                      title="Expand to Full Screen"
                    >
                      <Icon name="maximize" className="w-4 h-4" />
                    </button>
                  </div>
                </div>

                {/* Box 4 search filter & Select All controls */}
                {matchResults && (
                  <div className="flex flex-col gap-2">
                    <div className="flex justify-between items-center text-[10px]">
                      <span className="text-slate-400">Check off missing services to mark as added:</span>
                      <div className="flex gap-2">
                        <button onClick={selectAllNew} className="text-rose-400 hover:text-rose-300 font-bold">Check All</button>
                        <span className="text-slate-700">|</span>
                        <button onClick={deselectAllNew} className="text-slate-400 hover:text-white font-bold">Uncheck All</button>
                      </div>
                    </div>
                    <div className="relative">
                      <span className="absolute inset-y-0 left-0 pl-3 flex items-center pointer-events-none text-slate-500">
                        <Icon name="search" className="w-3.5 h-3.5" />
                      </span>
                      <input 
                        type="text" 
                        placeholder="Search services to be added..." 
                        value={newSearchTerm}
                        onChange={(e) => setNewSearchTerm(e.target.value)}
                        className="glass-input text-[11px] pl-9 pr-4 py-1.5 rounded-lg w-full bg-dark-950"
                      />
                    </div>
                  </div>
                )}

                <div className="flex-grow overflow-y-auto border border-white/5 rounded-xl bg-dark-950/40 p-2 max-h-[310px] min-h-[200px] relative">
                  {matchResults ? (
                    filteredNewServices.length > 0 ? (
                      <div className="flex flex-col gap-1.5">
                        {filteredNewServices.map((stdName, idx) => (
                          <div key={idx} className="p-2.5 rounded bg-rose-950/10 border border-rose-900/10 flex gap-2.5 items-start text-xs hover:border-rose-900/20 transition-all">
                            <input 
                              type="checkbox"
                              checked={selectedNew.has(stdName)}
                              onChange={() => toggleNew(stdName)}
                              className="w-3.5 h-3.5 mt-0.5 rounded border-slate-700 bg-slate-900 text-rose-500 focus:ring-rose-500 focus:ring-offset-dark-950 cursor-pointer accent-rose-500 flex-shrink-0"
                            />
                            <div className="flex-grow flex flex-col gap-1 min-w-0">
                              <div className="flex items-center justify-between font-semibold">
                                <span className="text-rose-300 font-bold truncate pr-2" title="Missing standard service to add">{stdName}</span>
                                <span className="text-rose-400 font-mono text-[9px] font-bold px-1.5 py-0.5 rounded bg-rose-950/40 border border-rose-800/20 uppercase flex-shrink-0">
                                  Missing
                                </span>
                              </div>
                              <div className="text-[10px] text-slate-500 flex items-center justify-between mt-1">
                                <div>
                                  <span className="text-slate-400">Status:</span> <strong className="text-slate-300">Standard Service</strong>
                                </div>
                                <div className="text-rose-400/70 font-semibold">
                                  Needs Creation
                                </div>
                              </div>
                            </div>
                          </div>
                        ))}
                      </div>
                    ) : (
                      <div className="absolute inset-0 flex items-center justify-center text-center p-6 text-slate-500 text-xs italic">
                        All pasted services already exist in standard system! No new entries need to be added.
                      </div>
                    )
                  ) : (
                    <div className="absolute inset-0 flex flex-col items-center justify-center text-center p-6 text-slate-500 text-xs italic">
                      <Icon name="x-circle" className="w-8 h-8 mb-2 opacity-30" />
                      Services that do not match the system master (new services) will appear here after clicking "Standardize".
                    </div>
                  )}
                </div>
              </div>

              {/* === BOX 5 (Small / Expandable): Combined Audit List === */}
              <div className="glass-panel p-5 rounded-2xl flex flex-col gap-3 border-teal-500/10 bg-teal-950/5 relative min-h-[160px] lg:col-span-2">
                <div className="flex justify-between items-center border-b border-white/5 pb-2">
                  <h3 className="text-sm font-display font-bold text-slate-200 flex items-center gap-2">
                    <span className="w-4 h-4 rounded-lg bg-teal-500/20 text-teal-400 flex items-center justify-center font-sans text-[10px]">5</span>
                    Final Database Services Audit (Combined List)
                  </h3>
                  <div className="flex items-center space-x-2">
                    <span className="text-[10px] font-bold px-2 py-0.5 rounded bg-slate-900 border border-white/5 text-slate-400 font-mono">
                      Final Total: <strong className="text-teal-400">{combinedServicesList.length}</strong>
                    </span>
                    <button 
                      onClick={() => setMaximizedBox('box5')}
                      className="text-slate-400 hover:text-white p-1 rounded hover:bg-white/5 transition-colors"
                      title="Expand to Full Screen"
                    >
                      <Icon name="maximize" className="w-3.5 h-3.5" />
                    </button>
                  </div>
                </div>

                <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 py-1">
                  <p className="text-xs text-slate-400">
                    This lists all unique services that will reside in your database once matching renames are executed and your selected new services are added.
                    <span className="text-slate-500 block mt-0.5">
                      ({selectedExisting.size} of {existingServicesList.length} existing checked + {selectedNew.size} of {missingStandardServices.length} new checked)
                    </span>
                  </p>
                  
                  {matchResults && (
                    <div className="flex gap-2">
                      <button 
                        onClick={() => {
                          navigator.clipboard.writeText(JSON.stringify(combinedServicesList, null, 2));
                          showAlert('success', 'Combined services array copied to clipboard!');
                        }}
                        className="bg-dark-800 hover:bg-dark-700 text-slate-300 px-2.5 py-1 rounded border border-slate-800 text-[10px] font-semibold flex items-center gap-1 transition-all"
                      >
                        <Icon name="copy" className="w-3 h-3" /> Copy Array
                      </button>
                      <button 
                        onClick={() => setMaximizedBox('box5')}
                        className="bg-teal-600/20 hover:bg-teal-600/30 text-teal-300 border border-teal-500/20 px-2.5 py-1 rounded text-[10px] font-semibold flex items-center gap-1 transition-all"
                      >
                        <Icon name="maximize" className="w-3 h-3" /> View & Audit List
                      </button>
                    </div>
                  )}
                </div>

                {matchResults ? (
                  <div className="bg-dark-950/60 p-2.5 border border-white/5 rounded-lg overflow-y-auto max-h-[80px] text-left">
                    <div className="text-[10px] font-mono text-slate-400 select-all truncate">
                      {JSON.stringify(combinedServicesList)}
                    </div>
                  </div>
                ) : (
                  <div className="text-center text-slate-500 text-xs italic py-2">
                    Combined database audit list will appear here after clicking "Standardize".
                  </div>
                )}
              </div>

            </section>

            {/* MongoDB Update Script Section */}
            {matchResults && (
              <section className="glass-panel p-6 rounded-2xl border-white/5 shadow-xl flex flex-col gap-4 animate-slide-up mt-6">
                <div className="flex justify-between items-center border-b border-white/5 pb-3">
                  <div className="flex items-center gap-2.5">
                    <div className="bg-teal-500/10 p-2 rounded-lg border border-teal-500/20 text-teal-400">
                      <Icon name="database" className="w-5 h-5" />
                    </div>
                    <div>
                      <h3 className="text-md font-display font-bold text-slate-200">MongoDB Database Standardisation Script</h3>
                      <p className="text-xs text-slate-400 mt-0.5">Execute this BulkWrite query in Studio 3T or Mongo Shell to rename and standardise services in your database.</p>
                    </div>
                  </div>
                  <button
                    onClick={() => {
                      navigator.clipboard.writeText(mongoUpdateQuery);
                      showAlert('success', 'MongoDB update script copied to clipboard!');
                    }}
                    className="bg-teal-600 hover:bg-teal-500 text-white px-3 py-1.5 rounded-lg border border-teal-500/50 text-xs font-semibold flex items-center gap-1.5 transition-all shadow-md"
                  >
                    <Icon name="copy" className="w-3.5 h-3.5" /> Copy MongoDB Query
                  </button>
                </div>

                <div className="bg-dark-950/80 p-4 border border-white/5 rounded-xl max-h-[300px] overflow-y-auto relative">
                  <pre className="font-mono text-xs text-emerald-400 whitespace-pre-wrap select-all font-medium">
                    {mongoUpdateQuery}
                  </pre>
                </div>
                
                <div className="text-[10px] text-slate-500 flex items-center gap-1.5 pl-1.5">
                  <Icon name="info" className="w-3.5 h-3.5 text-teal-400" />
                  <span>The script automatically targeted the active <strong>siteId</strong> parsed from your pasted JSON. Ensure you are connected to the correct database (collection <code>work_order_service_preference</code>) before running.</span>
                </div>
              </section>
            )}
          </>
        )}

        {/* === THE STANDARDIZATION SUMMARY & AUDIT TAB === */}
        {activeTab === "summary" && (
          <div className="flex flex-col gap-6 animate-slide-up w-full">
            
            {/* 1. Audit Metrics Cards */}
            {matchResults ? (
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
                
                {/* Card 1: Total Processed */}
                <div className="glass-panel p-5 rounded-2xl border-white/5 bg-slate-900/40 flex items-center justify-between">
                  <div>
                    <span className="text-[10px] uppercase font-bold text-slate-500 tracking-wider">Total Processed</span>
                    <h3 className="text-2xl font-display font-extrabold text-white mt-1">{metrics.total}</h3>
                    <p className="text-[10px] text-slate-400 mt-1">Unique services in input</p>
                  </div>
                  <div className="bg-slate-800/80 p-3 rounded-xl border border-slate-700/50 text-slate-300">
                    <Icon name="database" className="w-6 h-6" />
                  </div>
                </div>

                {/* Card 2: Perfect Matches */}
                <div className="glass-panel p-5 rounded-2xl border-white/5 bg-emerald-950/10 flex items-center justify-between">
                  <div>
                    <span className="text-[10px] uppercase font-bold text-emerald-500 tracking-wider">Perfect Matches</span>
                    <h3 className="text-2xl font-display font-extrabold text-emerald-400 mt-1">
                      {auditReportList.filter(item => item.action === "Perfect Match").length}
                    </h3>
                    <p className="text-[10px] text-slate-400 mt-1">
                      {((auditReportList.filter(item => item.action === "Perfect Match").length / (metrics.total || 1)) * 100).toFixed(1)}% of processed
                    </p>
                  </div>
                  <div className="bg-emerald-500/10 p-3 rounded-xl border border-emerald-500/20 text-emerald-400 shadow-[0_0_15px_rgba(16,185,129,0.1)]">
                    <Icon name="shield-check" className="w-6 h-6" />
                  </div>
                </div>

                {/* Card 3: Casing & Spelling Corrected */}
                <div className="glass-panel p-5 rounded-2xl border-white/5 bg-teal-950/10 flex items-center justify-between">
                  <div>
                    <span className="text-[10px] uppercase font-bold text-teal-500 tracking-wider">Corrected & Standardized</span>
                    <h3 className="text-2xl font-display font-extrabold text-teal-400 mt-1">
                      {auditReportList.filter(item => item.action === "Casing Corrected" || item.action === "Fuzzy Standardized").length}
                    </h3>
                    <p className="text-[10px] text-slate-400 mt-1">Spelling, casing, spaces fixed</p>
                  </div>
                  <div className="bg-teal-500/10 p-3 rounded-xl border border-teal-500/20 text-teal-400 shadow-[0_0_15px_rgba(20,184,166,0.1)]">
                    <Icon name="sliders" className="w-6 h-6" />
                  </div>
                </div>

                {/* Card 4: New Services Needed */}
                <div className="glass-panel p-5 rounded-2xl border-white/5 bg-rose-950/10 flex items-center justify-between">
                  <div>
                    <span className="text-[10px] uppercase font-bold text-rose-500 tracking-wider">New Services Added</span>
                    <h3 className="text-2xl font-display font-extrabold text-rose-400 mt-1">
                      {auditReportList.filter(item => item.action === "Needs Database Addition" || item.action === "Requires Software Creation").length}
                    </h3>
                    <p className="text-[10px] text-slate-400 mt-1">Checked missing master services</p>
                  </div>
                  <div className="bg-rose-500/10 p-3 rounded-xl border border-rose-500/20 text-rose-400 shadow-[0_0_15px_rgba(244,63,94,0.1)]">
                    <Icon name="alert-triangle" className="w-6 h-6" />
                  </div>
                </div>

              </div>
            ) : null}

            {/* 2. Audit Table panel */}
            <div className="glass-panel p-6 rounded-2xl flex flex-col gap-4 border-white/5 shadow-xl min-h-[500px]">
              
              {/* Table Controls */}
              <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 border-b border-white/5 pb-4">
                <div>
                  <h3 className="text-lg font-display font-bold text-white">Standardization Audit Ledger</h3>
                  <p className="text-xs text-slate-400 mt-0.5">Comprehensive review of casing corrections, spacing problems, naming typos, and missing services.</p>
                </div>
                
                {matchResults && (
                  <div className="flex flex-col sm:flex-row gap-3">
                    {/* Search Input */}
                    <div className="relative w-full sm:w-64">
                      <span className="absolute inset-y-0 left-0 pl-3 flex items-center pointer-events-none text-slate-500">
                        <Icon name="search" className="w-4 h-4" />
                      </span>
                      <input 
                        type="text" 
                        placeholder="Search audit details..." 
                        value={summarySearchTerm}
                        onChange={(e) => setSummarySearchTerm(e.target.value)}
                        className="glass-input text-xs pl-10 pr-4 py-2 rounded-xl w-full bg-dark-950 border-white/10"
                      />
                    </div>

                    {/* Status Filter */}
                    <select
                      value={summaryFilterStatus}
                      onChange={(e) => setSummaryFilterStatus(e.target.value)}
                      className="glass-input text-xs px-3 py-2 rounded-xl bg-dark-950 border-white/10 text-slate-300"
                    >
                      <option value="all">All Actions</option>
                      <option value="corrected">Corrected Names only</option>
                      <option value="exact">Perfect Matches only</option>
                      <option value="new">Database Creation required</option>
                    </select>
                  </div>
                )}
              </div>

              {/* The Audit Table itself */}
              <div className="flex-grow overflow-x-auto relative">
                {matchResults ? (
                  filteredAuditReport.length > 0 ? (
                    <table className="w-full text-left text-xs border-collapse">
                      <thead>
                        <tr className="border-b border-white/5 text-slate-500 font-bold uppercase tracking-wider font-sans">
                          <th className="py-3 px-4">Source Category</th>
                          <th className="py-3 px-4">Original Name (Input)</th>
                          <th className="py-3 px-4">Standardized Name</th>
                          <th className="py-3 px-4">Conversion Action</th>
                          <th className="py-3 px-4">What Was Wrong / Audit Reason</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-white/[0.02]">
                        {filteredAuditReport.map((item, idx) => (
                          <tr key={idx} className="hover:bg-white/[0.01] transition-colors group">
                            <td className="py-3.5 px-4 font-semibold text-slate-500">
                              <span className={`inline-flex items-center gap-1.5 px-2 py-0.5 rounded text-[10px] font-semibold border ${
                                item.source === "Pasted Database Input" 
                                  ? "bg-slate-900 border-white/5 text-slate-300" 
                                  : "bg-slate-900 border-white/5 text-slate-400"
                              }`}>
                                {item.source}
                              </span>
                            </td>
                            
                            <td className="py-3.5 px-4 font-mono font-medium text-slate-300 truncate max-w-[280px]" title={item.originalName}>
                              {item.originalName}
                            </td>
                            
                            <td className="py-3.5 px-4 font-mono font-medium text-teal-300 truncate max-w-[280px]" title={item.standardName}>
                              {item.standardName}
                            </td>
                            
                            <td className="py-3.5 px-4">
                              <span className={`inline-block px-2.5 py-1 rounded-lg border text-[10px] font-bold tracking-tight ${item.actionClass}`}>
                                {item.action}
                              </span>
                            </td>
                            
                            <td className="py-3.5 px-4 text-slate-400 font-sans leading-relaxed">
                              <div className="flex items-center gap-2">
                                {item.action !== "Perfect Match" ? (
                                  <Icon name="info" className="w-3.5 h-3.5 text-teal-500 flex-shrink-0" />
                                ) : (
                                  <Icon name="check-circle" className="w-3.5 h-3.5 text-emerald-500 flex-shrink-0" />
                                )}
                                <span>{item.verdict}</span>
                              </div>
                              {item.isDuplicate && (
                                <div className="text-[10px] text-orange-400 font-semibold mt-1 flex items-center gap-1">
                                  <Icon name="alert-triangle" className="w-3 h-3 flex-shrink-0" />
                                  Duplicate mapping exists for this target.
                                </div>
                              )}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  ) : (
                    <div className="absolute inset-0 flex flex-col items-center justify-center text-center p-12 text-slate-500 italic">
                      <Icon name="search" className="w-8 h-8 mb-2 opacity-30" />
                      No audit entries match the active search filters.
                    </div>
                  )
                ) : (
                  <div className="absolute inset-0 flex flex-col items-center justify-center text-center p-12 text-slate-500 italic">
                    <Icon name="file-json" className="w-12 h-12 mb-3 opacity-20" />
                    <h4 className="text-sm font-bold text-slate-400 not-italic">Audit Report is Empty</h4>
                    <p className="text-xs text-slate-500 mt-1 max-w-sm">Please paste your database service names in the "Active Match Dashboard" tab and click "Standardize" to run the detailed audit analysis!</p>
                  </div>
                )}
              </div>

            </div>

          </div>
        )}

          </main>

          {/* Footer */}
          <footer className="glass-panel border-t border-white/5 py-4 px-8 text-center text-xs text-slate-500 flex flex-col md:flex-row items-center justify-between gap-4 mt-auto">
            <div>
              <span>HotelOps Master Service Standardizer &copy; 2026. All rights reserved.</span>
            </div>
            <div className="flex space-x-4">
              <span className="hover:text-slate-400 transition-colors">v4.0.0 (Autonomic 4-Box Layout)</span>
              <span className="text-slate-700">|</span>
              <span className="hover:text-slate-400 transition-colors">Active Database Services Audit Tool</span>
            </div>
          </footer>

          {/* Full Screen Maximized Modal Overlay */}
          {maximizedBox !== null && (
            <div className="fixed inset-0 z-50 bg-dark-950/98 backdrop-blur-xl p-6 md:p-12 flex flex-col gap-6 animate-slide-up">
              
              {/* Modal Header */}
              <div className="flex justify-between items-center border-b border-white/10 pb-4">
                <div className="flex items-center space-x-3">
                  <div className={`p-2.5 rounded-xl text-white ${
                    maximizedBox === 'box1' ? 'bg-teal-500' :
                    maximizedBox === 'box2' ? 'bg-blue-500' :
                    maximizedBox === 'box3' ? 'bg-emerald-500' :
                    maximizedBox === 'box4' ? 'bg-rose-500' :
                    'bg-amber-500'
                  }`}>
                    <Icon name={
                      maximizedBox === 'box1' ? 'file-json' :
                      maximizedBox === 'box2' ? 'copy' :
                      maximizedBox === 'box3' ? 'check-square' :
                      maximizedBox === 'box4' ? 'alert-triangle' :
                      'database'
                    } className="w-6 h-6" />
                  </div>
                  <div>
                    <h2 className="text-2xl font-display font-extrabold text-white">
                      {maximizedBox === 'box1' && "Box 1: JSON Database Services Input"}
                      {maximizedBox === 'box2' && "Box 2: Standardized JSON Output"}
                      {maximizedBox === 'box3' && "Box 3: Already Existing Services"}
                      {maximizedBox === 'box4' && "Box 4: Services to be Added (New)"}
                      {maximizedBox === 'box5' && "Box 5: Combined Database Audit List"}
                    </h2>
                    <p className="text-xs text-slate-400 mt-0.5">Full screen interactive analysis mode</p>
                  </div>
                </div>

                <button 
                  onClick={() => setMaximizedBox(null)}
                  className="bg-dark-800 hover:bg-dark-700 text-slate-300 p-2.5 rounded-xl border border-slate-700 hover:border-slate-600 transition-all flex items-center gap-1.5 text-xs font-semibold"
                >
                  <Icon name="x" className="w-4 h-4" /> Close Full Screen
                </button>
              </div>

              {/* Modal Content */}
              <div className="flex-grow flex flex-col min-h-0 bg-dark-900/40 p-6 border border-white/5 rounded-2xl relative overflow-y-auto">
                {/* BOX 1 Maximized */}
                {maximizedBox === 'box1' && (
                  <div className="flex flex-col gap-4 h-full">
                    <div className="flex justify-between items-center text-xs">
                      <span className="text-slate-400">Pasted database JSON input space. Double check formatting below.</span>
                      <span className="text-teal-400 bg-teal-950/40 border border-teal-800/30 px-3 py-1 rounded font-mono">
                        Services Count: <strong>{jsonCount}</strong>
                      </span>
                    </div>
                    <textarea 
                      value={jsonRawText}
                      onChange={handleJsonTextareaChange}
                      className="glass-input font-mono text-xs p-4 rounded-xl flex-grow resize-none w-full h-full bg-dark-950 border-white/10"
                      placeholder="Paste database JSON here..."
                    />
                  </div>
                )}

                {/* BOX 2 Maximized */}
                {maximizedBox === 'box2' && (
                  <div className="flex flex-col gap-4 h-full">
                    <div className="flex justify-between items-center text-xs">
                      <span className="text-slate-400">Standardized output query array or objects.</span>
                      <div className="flex gap-2">
                        <button 
                          onClick={copyConvertedJsonToClipboard}
                          className="bg-dark-800 hover:bg-dark-700 text-slate-300 px-3 py-1.5 rounded border border-slate-800 text-xs font-semibold flex items-center gap-1"
                        >
                          <Icon name="copy" className="w-3.5 h-3.5" /> Copy Output
                        </button>
                        <button 
                          onClick={downloadConvertedJson}
                          className="bg-teal-600 hover:bg-teal-500 text-white px-3 py-1.5 rounded border border-teal-500/50 text-xs font-semibold flex items-center gap-1"
                        >
                          <Icon name="download" className="w-3.5 h-3.5" /> Download JSON
                        </button>
                      </div>
                    </div>
                    <div className="flex-grow bg-dark-950/80 p-6 border border-white/10 rounded-xl overflow-y-auto font-mono text-xs text-emerald-300">
                      {matchResults ? (
                        <pre className="whitespace-pre-wrap select-all font-medium">
                          {(() => {
                            const convertedData = matchResults.map(res => {
                              if (typeof res.originalItem === 'string') {
                                return res.standardizedName;
                              } else if (res.originalItem && typeof res.originalItem === 'object') {
                                const newItem = { ...res.originalItem };
                                newItem.service = res.standardizedName;
                                return newItem;
                              } else {
                                return { service: res.standardizedName };
                              }
                            });
                            const isOriginalNdjson = !jsonRawText.trim().startsWith('[');
                            return isOriginalNdjson 
                              ? convertedData.map(item => JSON.stringify(item)).join('\\n')
                              : JSON.stringify(convertedData, null, 2);
                          })()}
                        </pre>
                      ) : (
                        <div className="flex items-center justify-center h-full text-slate-500 italic">No matches evaluated yet. Run Standardization first.</div>
                      )}
                    </div>
                  </div>
                )}

                {/* BOX 3 Maximized */}
                {maximizedBox === 'box3' && (
                  <div className="flex flex-col gap-4 h-full">
                    <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 border-b border-white/5 pb-4">
                      <div className="flex items-center gap-4">
                        <span className="text-xs text-slate-400">Verify and check-off already existing standardized database entries.</span>
                        <div className="flex gap-2">
                          <button onClick={selectAllExisting} className="px-2.5 py-1 rounded bg-teal-950/40 hover:bg-teal-950/60 border border-teal-800/30 text-teal-400 text-[10px] font-bold">Select All</button>
                          <button onClick={deselectAllExisting} className="px-2.5 py-1 rounded bg-rose-950/40 hover:bg-rose-950/60 border border-rose-800/30 text-rose-400 text-[10px] font-bold">Deselect All</button>
                        </div>
                      </div>
                      <div className="relative w-full md:w-80">
                        <span className="absolute inset-y-0 left-0 pl-3 flex items-center pointer-events-none text-slate-500">
                          <Icon name="search" className="w-4 h-4" />
                        </span>
                        <input 
                          type="text" 
                          placeholder="Search existing services list..." 
                          value={existingSearchTerm}
                          onChange={(e) => setExistingSearchTerm(e.target.value)}
                          className="glass-input text-xs pl-10 pr-4 py-2 rounded-xl w-full bg-dark-950 border-white/10"
                        />
                      </div>
                    </div>

                    <div className="flex-grow overflow-y-auto">
                      {matchResults ? (
                        filteredExistingServices.length > 0 ? (
                          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
                            {filteredExistingServices.map((res, idx) => (
                              <div key={idx} className="p-4 rounded-xl bg-dark-900/60 border border-white/5 flex gap-3 items-start hover:border-white/10 transition-all">
                                <input 
                                  type="checkbox"
                                  checked={selectedExisting.has(res.standardizedName)}
                                  onChange={() => toggleExisting(res.standardizedName)}
                                  className="w-4 h-4 mt-0.5 rounded border-slate-700 bg-slate-900 text-teal-500 focus:ring-teal-500 focus:ring-offset-dark-950 cursor-pointer accent-teal-500"
                                />
                                <div className="flex-grow flex flex-col gap-1.5 min-w-0">
                                  <div className="flex items-center justify-between font-semibold font-sans">
                                    <span className="text-slate-200 truncate pr-2 text-xs" title={res.originalName}>{res.originalName}</span>
                                    <span className="text-emerald-400 font-mono text-[10px] font-bold px-1.5 py-0.5 rounded bg-emerald-950/30 border border-emerald-800/20 flex-shrink-0">
                                      {res.matchScore === 1.0 ? "Exact" : res.matchScore}
                                    </span>
                                  </div>
                                  <div className="text-[10px] text-slate-500 flex items-center gap-1 font-sans">
                                    <Icon name="check-square" className="w-3 h-3 text-teal-400 flex-shrink-0" />
                                    <span className="text-slate-400 font-bold">Standard:</span>
                                    <span className="text-teal-300 font-mono truncate">{res.standardizedName}</span>
                                  </div>
                                  {res.isDuplicate && (
                                    <div className="text-[9px] text-orange-400 font-semibold flex items-center gap-1">
                                      <Icon name="alert-triangle" className="w-2.5 h-2.5" />
                                      Duplicate standard target map detected
                                    </div>
                                  )}
                                </div>
                              </div>
                            ))}
                          </div>
                        ) : (
                          <div className="flex items-center justify-center h-full text-slate-500 italic">No matching existing services.</div>
                        )
                      ) : (
                        <div className="flex items-center justify-center h-full text-slate-500 italic">No matches evaluated. Run Standardization first.</div>
                      )}
                    </div>
                  </div>
                )}

                {/* BOX 4 Maximized */}
                {maximizedBox === 'box4' && (
                  <div className="flex flex-col gap-4 h-full">
                    <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 border-b border-white/5 pb-4">
                      <div className="flex items-center gap-4">
                        <span className="text-xs text-slate-400">Audit and check-off the missing system standard services you want to create.</span>
                        <div className="flex gap-2">
                          <button onClick={selectAllNew} className="px-2.5 py-1 rounded bg-rose-950/40 hover:bg-rose-950/60 border border-rose-800/30 text-rose-400 text-[10px] font-bold">Select All</button>
                          <button onClick={deselectAllNew} className="px-2.5 py-1 rounded bg-slate-900 hover:bg-white/5 border border-white/5 text-slate-400 text-[10px] font-bold">Deselect All</button>
                        </div>
                      </div>
                      <div className="relative w-full md:w-80">
                        <span className="absolute inset-y-0 left-0 pl-3 flex items-center pointer-events-none text-slate-500">
                          <Icon name="search" className="w-4 h-4" />
                        </span>
                        <input 
                          type="text" 
                          placeholder="Search missing services to add..." 
                          value={newSearchTerm}
                          onChange={(e) => setNewSearchTerm(e.target.value)}
                          className="glass-input text-xs pl-10 pr-4 py-2 rounded-xl w-full bg-dark-950 border-white/10"
                        />
                      </div>
                    </div>

                    <div className="flex-grow overflow-y-auto">
                      {matchResults ? (
                        filteredNewServices.length > 0 ? (
                          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
                            {filteredNewServices.map((stdName, idx) => (
                              <div key={idx} className="p-4 rounded-xl bg-rose-950/5 border border-rose-900/10 flex gap-3 items-start hover:border-rose-900/20 transition-all">
                                <input 
                                  type="checkbox"
                                  checked={selectedNew.has(stdName)}
                                  onChange={() => toggleNew(stdName)}
                                  className="w-4 h-4 mt-0.5 rounded border-slate-700 bg-slate-900 text-rose-500 focus:ring-rose-500 focus:ring-offset-dark-950 cursor-pointer accent-rose-500"
                                />
                                <div className="flex-grow flex flex-col gap-1 min-w-0 text-xs font-sans">
                                  <div className="flex items-center justify-between font-semibold">
                                    <span className="text-rose-300 font-bold truncate pr-2" title={stdName}>{stdName}</span>
                                    <span className="text-rose-400 font-mono text-[9px] font-bold px-1.5 py-0.5 rounded bg-rose-950/40 border border-rose-800/20 uppercase flex-shrink-0">
                                      Missing
                                    </span>
                                  </div>
                                  <div className="text-[10px] text-slate-500 flex items-center justify-between mt-1">
                                    <div>Status: <strong className="text-slate-300">Standard Service</strong></div>
                                    <div className="text-rose-400/80 font-bold">Needs Creation</div>
                                  </div>
                                </div>
                              </div>
                            ))}
                          </div>
                        ) : (
                          <div className="flex items-center justify-center h-full text-slate-500 italic">No matching missing services.</div>
                        )
                      ) : (
                        <div className="flex items-center justify-center h-full text-slate-500 italic">No matches evaluated. Run Standardization first.</div>
                      )}
                    </div>
                  </div>
                )}

                {/* BOX 5 Maximized */}
                {maximizedBox === 'box5' && (
                  <div className="flex flex-col gap-4 h-full">
                    <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 border-b border-white/5 pb-4">
                      <div>
                        <span className="text-xs text-slate-400 font-sans">
                          Complete array of services in the database after standardized renames are executed and checked new ones are created.
                        </span>
                        <div className="text-[11px] text-teal-400 font-bold mt-1 font-sans">
                          Total Active Services: {combinedServicesList.length} ({selectedExisting.size} existing + {selectedNew.size} added new)
                        </div>
                      </div>
                      <button 
                        onClick={() => {
                          navigator.clipboard.writeText(JSON.stringify(combinedServicesList, null, 2));
                          showAlert('success', 'Combined services array copied!');
                        }}
                        className="bg-teal-600 hover:bg-teal-500 text-white px-4 py-2 rounded-xl text-xs font-semibold flex items-center gap-1.5 shadow-md shadow-teal-600/10 font-sans"
                      >
                        <Icon name="copy" className="w-4 h-4" /> Copy Complete Array List
                      </button>
                    </div>

                    <div className="grid grid-cols-1 lg:grid-cols-3 gap-6 flex-grow min-h-0">
                      
                      {/* Left: Code Output */}
                      <div className="lg:col-span-1 bg-dark-950 p-4 border border-white/5 rounded-xl overflow-y-auto flex flex-col">
                        <span className="text-[10px] uppercase tracking-wider font-bold text-slate-500 mb-2 font-sans">Array Representation</span>
                        <pre className="font-mono text-xs text-emerald-400 whitespace-pre-wrap select-all flex-grow min-h-0">
                          {JSON.stringify(combinedServicesList, null, 2)}
                        </pre>
                      </div>

                      {/* Right: Grid of Items */}
                      <div className="lg:col-span-2 bg-dark-950/40 p-4 border border-white/5 rounded-xl overflow-y-auto flex flex-col">
                        <span className="text-[10px] uppercase tracking-wider font-bold text-slate-500 mb-2 font-sans">Audited Services List</span>
                        <div className="grid grid-cols-1 md:grid-cols-2 gap-3 overflow-y-auto pr-2">
                          {combinedServicesList.map((service, idx) => {
                            const isExisting = selectedExisting.has(service);
                            return (
                              <div key={idx} className={`p-2.5 rounded-lg border text-xs flex items-center justify-between font-sans ${
                                isExisting 
                                  ? 'bg-emerald-950/10 border-emerald-500/10 text-emerald-300' 
                                  : 'bg-rose-950/10 border-rose-500/10 text-rose-300'
                              }`}>
                                <div className="flex items-center gap-2 min-w-0">
                                  <span className="text-[10px] text-slate-500 font-mono w-6">{idx + 1}.</span>
                                  <span className="font-semibold truncate">{service}</span>
                                </div>
                                <span className={`px-2 py-0.5 rounded text-[8px] font-mono uppercase font-bold flex-shrink-0 ${
                                  isExisting ? 'bg-emerald-950/40 border border-emerald-800/30 text-emerald-400' : 'bg-rose-950/40 border border-rose-800/30 text-rose-400'
                                }`}>
                                  {isExisting ? 'Existing' : 'Added New'}
                                </span>
                              </div>
                            );
                          })}
                        </div>
                      </div>

                    </div>
                  </div>
                )}
              </div>
            </div>
          )}

        </div>
      );
    };

    const root = ReactDOM.createRoot(document.getElementById('root'));
    root.render(<App />);
  </script>
</body>
</html>
"""

    # Do the simple replacement
    output_html = html_template.replace("__SERVICES_PLACEHOLDER__", services_js_array)

    with open('index.html', 'w', encoding='utf-8') as out_f:
        out_f.write(output_html)
        
    print("SUCCESS: index.html has been generated successfully and written to c:/Users/abish/OneDrive/Desktop/Antigravity/SLA CM/index.html")

if __name__ == '__main__':
    main()
