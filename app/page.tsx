"use client"
import { useState, useEffect, useRef } from 'react';

// ============================================================
// LUMZY INTERN ONBOARDING FORM
// ============================================================
// Simple, single-purpose form:
//   1. Intern fills out their details
//   2. On submit, POST to Power Automate webhook
//   3. Power Automate appends a row to Emp Data.xlsx on SharePoint
//      (Employee ID and Work Email are generated server-side)
// No artifact storage, no GitHub, no PDF upload.
// ============================================================

// Next.js API submission settings
const SUBMIT_TIMEOUT_MS = 30000;

const LUMZY_LOGO_URL = 'data:image/png;base64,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';

const MANAGERS: Record<string, string> = {
  'Saksham Srivastava': 'saksham.srivastava@lumzy.in',
  'Shikhardeep Bhatnagar': 'shikhar@lumzy.in',
  // 'Anjali Saxena': 'anjali.saxena@lumzy.in',
};

const DEPARTMENTS = ['Engineering', '3D Design', 'Interaction Designing', 'Leadership', 'Other'];
const WORK_LOCATIONS = ['Remote', 'Hybrid', 'On-site'];
const TSHIRT_SIZES = ['XS', 'S', 'M', 'L', 'XL', 'XXL'];
const ADDRESS_TYPES = ['Home', 'Rent', 'Hostel', 'College Hostel', 'PG', 'Other'];

// ============================================================
// CALENDAR PICKER
// ============================================================
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June',
                'July', 'August', 'September', 'October', 'November', 'December'];
const WEEKDAYS = ['Su', 'Mo', 'Tu', 'We', 'Th', 'Fr', 'Sa'];

const pad2 = (n: number | string) => String(n).padStart(2, '0');
const toISO = (y: number, m: number, d: number) => `${y}-${pad2(m + 1)}-${pad2(d)}`;
const parseISO = (s: string | null | undefined) => {
  if (!s) return null;
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  return { y: +m[1], m: +m[2] - 1, d: +m[3] };
};
const formatDisplay = (s: string) => {
  const p = parseISO(s);
  if (!p) return '';
  return `${pad2(p.d)} ${MONTHS[p.m].slice(0, 3)} ${p.y}`;
};

interface CalendarPickerProps {
  value: string;
  onChange: (val: string) => void;
  onBlur?: () => void;
  error?: boolean | string | null;
  defaultView?: 'today' | 'past20';
  minYear?: number;
  maxYear?: number;
}

const CalendarPicker = ({ value, onChange, onBlur, error, defaultView = 'today', minYear, maxYear }: CalendarPickerProps) => {
  const today = new Date();
  const todayISO = toISO(today.getFullYear(), today.getMonth(), today.getDate());
  const initialDate = parseISO(value) || (
    defaultView === 'past20'
      ? { y: today.getFullYear() - 20, m: today.getMonth(), d: 1 }
      : { y: today.getFullYear(), m: today.getMonth(), d: today.getDate() }
  );

  const [open, setOpen] = useState(false);
  const [viewYear, setViewYear] = useState(initialDate.y);
  const [viewMonth, setViewMonth] = useState(initialDate.m);
  const [pickerMode, setPickerMode] = useState('day');
  const wrapperRef = useRef<HTMLDivElement>(null);

  const minY = minYear || 1940;
  const maxY = maxYear || today.getFullYear() + 5;

  useEffect(() => {
    if (!open) return;
    const onClickOutside = (e: MouseEvent) => {
      if (wrapperRef.current && !wrapperRef.current.contains(e.target as Node)) {
        setOpen(false);
        setPickerMode('day');
        if (onBlur) onBlur();
      }
    };
    document.addEventListener('mousedown', onClickOutside);
    return () => document.removeEventListener('mousedown', onClickOutside);
  }, [open, onBlur]);

  useEffect(() => {
    const p = parseISO(value);
    if (p) {
      setViewYear(p.y);
      setViewMonth(p.m);
    }
  }, [value]);

  const daysInMonth = new Date(viewYear, viewMonth + 1, 0).getDate();
  const firstDayWeekday = new Date(viewYear, viewMonth, 1).getDay();

  const selectDate = (day: number) => {
    const iso = toISO(viewYear, viewMonth, day);
    onChange(iso);
    setOpen(false);
    setPickerMode('day');
    if (onBlur) onBlur();
  };

  const goPrev = () => {
    if (viewMonth === 0) { setViewMonth(11); setViewYear(viewYear - 1); }
    else setViewMonth(viewMonth - 1);
  };
  const goNext = () => {
    if (viewMonth === 11) { setViewMonth(0); setViewYear(viewYear + 1); }
    else setViewMonth(viewMonth + 1);
  };

  const days: (number | null)[] = [];
  for (let i = 0; i < firstDayWeekday; i++) days.push(null);
  for (let d = 1; d <= daysInMonth; d++) days.push(d);

  const selectedP = parseISO(value);

  const yearGridStart = Math.floor(viewYear / 12) * 12;
  const yearGrid: number[] = [];
  for (let i = 0; i < 12; i++) yearGrid.push(yearGridStart + i);

  return (
    <div className="cal-wrap" ref={wrapperRef}>
      <button type="button" className={`cal-trigger ${error ? 'error' : ''} ${open ? 'open' : ''}`} onClick={() => setOpen(!open)}>
        <span className={value ? '' : 'cal-placeholder'}>{value ? formatDisplay(value) : 'Select date'}</span>
        <svg width="16" height="16" viewBox="0 0 16 16" fill="none">
          <rect x="2" y="3" width="12" height="11" rx="1.5" stroke="#4ea1ff" strokeWidth="1.4" />
          <path d="M2 6H14" stroke="#4ea1ff" strokeWidth="1.4" />
          <path d="M5 1.5V4M11 1.5V4" stroke="#4ea1ff" strokeWidth="1.4" strokeLinecap="round" />
        </svg>
      </button>
      {open && (
        <div className="cal-popover">
          {pickerMode === 'day' && (
            <>
              <div className="cal-header">
                <button type="button" className="cal-nav" onClick={goPrev}>
                  <svg width="14" height="14" viewBox="0 0 14 14" fill="none"><path d="M9 2L4 7L9 12" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" /></svg>
                </button>
                <button type="button" className="cal-title" onClick={() => setPickerMode('month')}>{MONTHS[viewMonth]}</button>
                <button type="button" className="cal-title" onClick={() => setPickerMode('year')}>{viewYear}</button>
                <button type="button" className="cal-nav" onClick={goNext}>
                  <svg width="14" height="14" viewBox="0 0 14 14" fill="none"><path d="M5 2L10 7L5 12" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" /></svg>
                </button>
              </div>
              <div className="cal-weekdays">{WEEKDAYS.map((w) => <div key={w} className="cal-weekday">{w}</div>)}</div>
              <div className="cal-days">
                {days.map((d, i) => {
                  if (d === null) return <div key={i} className="cal-day-empty" />;
                  const iso = toISO(viewYear, viewMonth, d);
                  const isSelected = selectedP && selectedP.y === viewYear && selectedP.m === viewMonth && selectedP.d === d;
                  const isToday = iso === todayISO;
                  return (
                    <button key={i} type="button" className={`cal-day ${isSelected ? 'selected' : ''} ${isToday ? 'today' : ''}`} onClick={() => selectDate(d)}>
                      {d}
                    </button>
                  );
                })}
              </div>
              <div className="cal-footer">
                <button type="button" className="cal-foot-btn" onClick={() => {
                  const t = new Date();
                  setViewYear(t.getFullYear()); setViewMonth(t.getMonth()); selectDate(t.getDate());
                }}>Today</button>
                <button type="button" className="cal-foot-btn cal-foot-clear" onClick={() => {
                  onChange(''); setOpen(false); if (onBlur) onBlur();
                }}>Clear</button>
              </div>
            </>
          )}
          {pickerMode === 'month' && (
            <>
              <div className="cal-header">
                <button type="button" className="cal-title" onClick={() => setPickerMode('day')}>← {viewYear}</button>
              </div>
              <div className="cal-month-grid">
                {MONTHS.map((m, i) => (
                  <button key={m} type="button" className={`cal-month-btn ${i === viewMonth ? 'selected' : ''}`} onClick={() => { setViewMonth(i); setPickerMode('day'); }}>
                    {m.slice(0, 3)}
                  </button>
                ))}
              </div>
            </>
          )}
          {pickerMode === 'year' && (
            <>
              <div className="cal-header">
                <button type="button" className="cal-nav" onClick={() => setViewYear(viewYear - 12)}>
                  <svg width="14" height="14" viewBox="0 0 14 14" fill="none"><path d="M9 2L4 7L9 12" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" /></svg>
                </button>
                <button type="button" className="cal-title" onClick={() => setPickerMode('day')}>{yearGrid[0]} – {yearGrid[11]}</button>
                <button type="button" className="cal-nav" onClick={() => setViewYear(viewYear + 12)}>
                  <svg width="14" height="14" viewBox="0 0 14 14" fill="none"><path d="M5 2L10 7L5 12" stroke="currentColor" strokeWidth="1.6" strokeLinecap="round" strokeLinejoin="round" /></svg>
                </button>
              </div>
              <div className="cal-year-grid">
                {yearGrid.map((y) => {
                  const disabled = y < minY || y > maxY;
                  return (
                    <button key={y} type="button" disabled={disabled} className={`cal-year-btn ${y === viewYear ? 'selected' : ''}`} onClick={() => { setViewYear(y); setPickerMode('day'); }}>
                      {y}
                    </button>
                  );
                })}
              </div>
            </>
          )}
        </div>
      )}
    </div>
  );
};

// ============================================================
// VALIDATORS
// ============================================================
const validators: Record<string, (v: string) => string | null> = {
  fullName: (v) => {
    if (!v || !v.trim()) return 'Full name is required';
    if (v.trim().length < 2) return 'Name is too short';
    if (!/^[A-Za-z\s.'-]+$/.test(v.trim())) return "Only letters, spaces, . ' - allowed";
    return null;
  },
  personalEmail: (v) => {
    if (!v || !v.trim()) return 'Personal email is required';
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v.trim())) return 'Enter a valid email address';
    return null;
  },
  phoneNumber: (v) => {
    if (!v || !v.trim()) return 'Phone number is required';
    const digits = v.replace(/\D/g, '');
    if (digits.length < 10 || digits.length > 13) return 'Enter a valid phone number';
    return null;
  },
  alternatePhone: (v) => {
    if (!v || !v.trim()) return 'Alternate phone number is required';
    const digits = v.replace(/\D/g, '');
    if (digits.length < 10 || digits.length > 13) return 'Enter a valid 10-digit phone number';
    return null;
  },
  department: (v) => (!v ? 'Select a department' : null),
  roleTitle: (v) => {
    if (!v || !v.trim()) return 'Role/title is required';
    if (v.trim().length < 3) return 'Role is too short';
    return null;
  },
  dateOfJoining: (v) => (!v ? 'Date of joining is required' : null),
  managerName: (v) => (!v ? 'Select a manager' : null),
  workLocation: (v) => (!v ? 'Select work location' : null),
  dob: (v) => {
    if (!v) return 'Date of birth is required';
    const d = new Date(v);
    if (isNaN(d.getTime())) return 'Invalid date';
    const age = (Date.now() - d.getTime()) / (365.25 * 24 * 60 * 60 * 1000);
    if (age < 16) return 'Must be at least 16 years old';
    if (age > 80) return 'Please check the date';
    return null;
  },
  tshirtSize: (v) => (!v ? 'Select a t-shirt size' : null),
  addressLine1: (v) => (!v || !v.trim() ? 'Address line 1 is required' : null),
  addressLine2: (v) => (!v || !v.trim() ? 'Address line 2 is required' : null),
  city: (v) => (!v || !v.trim() ? 'City is required' : null),
  state: (v) => (!v || !v.trim() ? 'State is required' : null),
  pincode: (v) => {
    if (!v || !v.trim()) return 'Pincode is required';
    if (!/^\d{4,10}$/.test(v.trim())) return 'Enter a valid pincode';
    return null;
  },
  country: (v) => (!v || !v.trim() ? 'Country is required' : null),
  addressType: (v) => (!v ? 'Select address type' : null),
  aadharNumber: (v) => {
    if (!v || !v.trim()) return 'Aadhar number is required';
    const digits = v.replace(/\s|-/g, '');
    if (!/^\d{12}$/.test(digits)) return 'Aadhar must be exactly 12 digits';
    return null;
  },
  panNumber: (v) => {
    if (!v || !v.trim()) return 'PAN number is required';
    if (!/^[A-Z]{5}[0-9]{4}[A-Z]$/.test(v.trim().toUpperCase())) {
      return 'PAN format: 5 letters, 4 digits, 1 letter (e.g. ABCDE1234F)';
    }
    return null;
  },
};

const FIELD_LABELS: Record<string, string> = {
  fullName: 'Full Name', personalEmail: 'Personal Email', phoneNumber: 'Phone Number',
  alternatePhone: 'Alternate Phone', department: 'Department', roleTitle: 'Role / Title',
  dateOfJoining: 'Date of Joining', managerName: 'Manager', workLocation: 'Work Location',
  dob: 'Date of Birth', tshirtSize: 'T-Shirt Size', addressLine1: 'Address Line 1',
  addressLine2: 'Address Line 2', city: 'City', state: 'State', pincode: 'Pincode',
  country: 'Country', addressType: 'Address Type', aadharNumber: 'Aadhar Number',
  panNumber: 'PAN Number',
};

const EMPTY_FORM = {
  fullName: '', personalEmail: '', phoneNumber: '', alternatePhone: '',
  department: '', roleTitle: '', dateOfJoining: '',
  managerName: '', workLocation: '', dob: '', tshirtSize: '',
  addressLine1: '', addressLine2: '', city: '', state: '',
  pincode: '', country: 'India', addressType: '',
  aadharNumber: '', panNumber: '',
};

// ============================================================
// COMPONENT
// ============================================================
export default function App() {
  const [form, setForm] = useState(EMPTY_FORM);
  const [errors, setErrors] = useState<Record<string, string | null>>({});
  const [touched, setTouched] = useState<Record<string, boolean>>({});
  const [phase, setPhase] = useState('ready'); // ready | submitting | submitted
  const [submitError, setSubmitError] = useState<string | null>(null);
  const [submissionWarning, setSubmissionWarning] = useState<string | null>(null);

  const setField = (key: string, value: string) => {
    setForm((f) => ({ ...f, [key]: value }));
    if (touched[key]) {
      const err = validators[key] ? validators[key](value) : null;
      setErrors((e) => ({ ...e, [key]: err }));
    }
  };

  const onBlur = (key: string) => {
    setTouched((t) => ({ ...t, [key]: true }));
    setForm((currentForm) => {
      const err = validators[key] ? validators[key](currentForm[key as keyof typeof EMPTY_FORM]) : null;
      setErrors((e) => ({ ...e, [key]: err }));
      return currentForm;
    });
  };

  const validateAll = () => {
    const newErrors: Record<string, string> = {};
    for (const key of Object.keys(validators)) {
      const err = validators[key](form[key as keyof typeof EMPTY_FORM]);
      if (err) newErrors[key] = err;
    }
    setErrors(newErrors);
    setTouched(Object.fromEntries(Object.keys(validators).map((k) => [k, true])));
    return { ok: Object.keys(newErrors).length === 0, errors: newErrors };
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setSubmitError(null);
    setSubmissionWarning(null);

    const { ok: valid, errors: validationErrors } = validateAll();
    if (!valid) {
      const missing = Object.keys(validationErrors).map((k) => FIELD_LABELS[k] || k);
      const banner = missing.length === 1
        ? `Please fix this field: ${missing[0]}`
        : `Please fix ${missing.length} fields: ${missing.slice(0, 5).join(', ')}${missing.length > 5 ? ` and ${missing.length - 5} more` : ''}`;
      setSubmitError(banner);
      setTimeout(() => {
        const el = document.querySelector('.submit-error');
        if (el) el.scrollIntoView({ behavior: 'smooth', block: 'center' });
      }, 50);
      return;
    }

    setPhase('submitting');

    const payload = {
      fullName: form.fullName.trim(),
      personalEmail: form.personalEmail.trim().toLowerCase(),
      phoneNumber: form.phoneNumber.trim(),
      alternatePhone: form.alternatePhone.trim(),
      department: form.department,
      roleTitle: form.roleTitle.trim(),
      employmentType: 'Intern',
      dateOfJoining: form.dateOfJoining,
      managerName: form.managerName,
      managerEmail: MANAGERS[form.managerName] || '',
      workLocation: form.workLocation,
      dob: form.dob,
      tshirtSize: form.tshirtSize,
      addressLine1: form.addressLine1.trim(),
      addressLine2: form.addressLine2.trim(),
      city: form.city.trim(),
      state: form.state.trim(),
      pincode: form.pincode.trim(),
      country: form.country.trim(),
      addressType: form.addressType,
      aadharNumber: form.aadharNumber.replace(/\s|-/g, ''),
      panNumber: form.panNumber.trim().toUpperCase(),
      submittedAt: new Date().toISOString(),
    };

    try {
      const controller = new AbortController();
      const timeoutId = setTimeout(() => controller.abort(), SUBMIT_TIMEOUT_MS);
      const response = await fetch('/api/submit', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload),
        signal: controller.signal,
      });
      clearTimeout(timeoutId);

      const result = await response.json();

      if (!response.ok) {
        setSubmitError(result.error || `Submission failed (HTTP ${response.status}). Please try again or contact HR.`);
        setPhase('ready');
        return;
      }
      setPhase('submitted');
    } catch (err: any) {
      console.error('Submit error:', err);
      if (err.name === 'AbortError') {
        setSubmitError('Submission timed out. Please check your connection and try again.');
      } else {
        setSubmitError(`Network error: ${err.message || err}. Please try again.`);
      }
      setPhase('ready');
    }
  };


  // ============================================================
  // STYLES
  // ============================================================
  const styles = `
    @import url('https://fonts.googleapis.com/css2?family=Orbitron:wght@500;700;900&family=Inter:wght@300;400;500;600;700&display=swap');
    * { box-sizing: border-box; margin: 0; padding: 0; }
    .lumzy-app {
      min-height: 100vh; width: 100%;
      background:
        radial-gradient(ellipse at 20% 10%, rgba(56, 119, 255, 0.18) 0%, transparent 50%),
        radial-gradient(ellipse at 80% 80%, rgba(78, 191, 255, 0.12) 0%, transparent 50%),
        radial-gradient(ellipse at 50% 50%, rgba(20, 40, 90, 0.4) 0%, transparent 70%),
        linear-gradient(180deg, #03061a 0%, #050b29 50%, #02040f 100%);
      color: #e8eeff; font-family: 'Inter', sans-serif;
      position: relative; overflow-x: hidden; padding: 48px 20px 80px;
    }
    .stars {
      position: fixed; inset: 0; pointer-events: none; z-index: 0;
      background-image:
        radial-gradient(1.2px 1.2px at 23% 17%, #ffffff 100%, transparent),
        radial-gradient(1px 1px at 71% 43%, #c9d8ff 100%, transparent),
        radial-gradient(1.5px 1.5px at 11% 81%, #ffffff 100%, transparent),
        radial-gradient(1px 1px at 89% 12%, #b8d0ff 100%, transparent),
        radial-gradient(1.2px 1.2px at 47% 67%, #ffffff 100%, transparent),
        radial-gradient(0.8px 0.8px at 33% 91%, #a8c4ff 100%, transparent),
        radial-gradient(1px 1px at 61% 28%, #ffffff 100%, transparent),
        radial-gradient(1.3px 1.3px at 83% 58%, #d4e3ff 100%, transparent),
        radial-gradient(0.7px 0.7px at 8% 38%, #ffffff 100%, transparent),
        radial-gradient(1.1px 1.1px at 95% 76%, #c0d4ff 100%, transparent),
        radial-gradient(0.9px 0.9px at 41% 7%, #ffffff 100%, transparent),
        radial-gradient(1px 1px at 17% 54%, #b8ccff 100%, transparent);
      opacity: 0.85; animation: twinkle 6s ease-in-out infinite alternate;
    }
    @keyframes twinkle { 0% { opacity: 0.55; } 100% { opacity: 0.95; } }
    .container { position: relative; z-index: 1; max-width: 980px; margin: 0 auto; }
    .header { display: flex; align-items: center; justify-content: center; margin-bottom: 12px; flex-wrap: wrap; }
    .brand-stack { display: flex; flex-direction: column; align-items: center; gap: 14px; }
    .brand-stack-sm { margin: 0 auto 32px; gap: 10px; }
    .brand-logo {
      max-width: 520px; width: 100%; height: auto;
      filter: drop-shadow(0 0 40px rgba(78, 161, 255, 0.5));
      animation: logoFloat 6s ease-in-out infinite;
    }
    @keyframes logoFloat {
      0%, 100% { transform: translateY(0); filter: drop-shadow(0 0 40px rgba(78, 161, 255, 0.5)); }
      50% { transform: translateY(-4px); filter: drop-shadow(0 0 56px rgba(78, 161, 255, 0.7)); }
    }
    .brand-logo-sm { max-width: 260px; width: 100%; height: auto; display: block; filter: drop-shadow(0 0 28px rgba(78, 161, 255, 0.45)); }
    .brand-tagline {
      font-family: 'Orbitron', sans-serif; font-weight: 500; font-size: 17px; letter-spacing: 6px;
      color: #ffffff; text-transform: uppercase;
      text-shadow: 0 0 12px rgba(255, 255, 255, 0.45), 0 0 24px rgba(120, 180, 255, 0.35);
      margin-top: 2px;
    }
    .brand-tagline-sm { font-size: 11px; letter-spacing: 4px; }
    @media (max-width: 640px) { .brand-tagline { font-size: 13px; letter-spacing: 4px; } }
    .heading-wrap { text-align: center; margin: 32px 0 12px; }
    .heading-eyebrow { font-size: 11px; letter-spacing: 6px; text-transform: uppercase; color: #4ea1ff; font-weight: 600; margin-bottom: 12px; }
    .heading-title {
      font-family: 'Orbitron', sans-serif; font-weight: 700; font-size: clamp(28px, 4vw, 44px); letter-spacing: 2px;
      background: linear-gradient(180deg, #ffffff 0%, #b9dcff 60%, #5a9eff 100%);
      -webkit-background-clip: text; background-clip: text; -webkit-text-fill-color: transparent;
    }
    .heading-sub { color: #8aa6d8; font-size: 14px; margin-top: 12px; font-weight: 300; max-width: 560px; margin-left: auto; margin-right: auto; }
    .form-card {
      background: linear-gradient(180deg, rgba(10, 22, 52, 0.7) 0%, rgba(6, 14, 36, 0.85) 100%);
      border: 1px solid rgba(78, 161, 255, 0.18); border-radius: 20px; padding: 40px 36px;
      backdrop-filter: blur(20px); -webkit-backdrop-filter: blur(20px);
      box-shadow: 0 30px 80px rgba(0, 0, 0, 0.5), 0 0 60px rgba(78, 161, 255, 0.08), inset 0 1px 0 rgba(255, 255, 255, 0.05);
      margin-top: 32px;
    }
    .section { margin-bottom: 36px; }
    .section-title {
      font-family: 'Orbitron', sans-serif; font-size: 13px; letter-spacing: 4px; text-transform: uppercase;
      color: #4ea1ff; margin-bottom: 22px; padding-bottom: 12px;
      border-bottom: 1px solid rgba(78, 161, 255, 0.15); display: flex; align-items: center; gap: 12px;
    }
    .section-title::before { content: ''; width: 6px; height: 6px; background: #4ea1ff; border-radius: 50%; box-shadow: 0 0 10px #4ea1ff; }
    .grid { display: grid; grid-template-columns: 1fr 1fr; gap: 20px 24px; }
    .grid-full { grid-column: 1 / -1; }
    @media (max-width: 640px) { .grid { grid-template-columns: 1fr; } }
    .field { display: flex; flex-direction: column; position: relative; }
    .field-label {
      font-size: 11px; letter-spacing: 2px; text-transform: uppercase; color: #8aa6d8;
      margin-bottom: 8px; font-weight: 600; display: flex; align-items: center; gap: 6px;
    }
    .field-required { color: #ff7a8a; font-size: 9px; }
    .field-input, .field-select {
      background: rgba(4, 10, 28, 0.7); border: 1px solid rgba(78, 161, 255, 0.18); border-radius: 10px;
      padding: 13px 16px; color: #e8eeff; font-family: 'Inter', sans-serif; font-size: 14px;
      font-weight: 400; transition: all 0.2s ease; width: 100%; outline: none;
    }
    .field-input::placeholder { color: #4a5d8a; }
    .field-input:focus, .field-select:focus {
      border-color: #4ea1ff;
      box-shadow: 0 0 0 3px rgba(78, 161, 255, 0.15), 0 0 20px rgba(78, 161, 255, 0.2);
      background: rgba(8, 18, 44, 0.85);
    }
    .field-input.error, .field-select.error { border-color: #ff7a8a; box-shadow: 0 0 0 3px rgba(255, 122, 138, 0.12); }
    .field-error { color: #ff9aa8; font-size: 11px; margin-top: 6px; letter-spacing: 0.3px; animation: shake 0.3s ease; }
    @keyframes shake { 0%, 100% { transform: translateX(0); } 25% { transform: translateX(-3px); } 75% { transform: translateX(3px); } }
    .field-help { color: #6892d4; font-size: 11px; margin-top: 6px; letter-spacing: 0.3px; font-style: italic; }
    .field-select {
      appearance: none; -webkit-appearance: none;
      background-image: url("data:image/svg+xml;utf8,<svg xmlns='http://www.w3.org/2000/svg' width='12' height='8' viewBox='0 0 12 8' fill='none'><path d='M1 1L6 6L11 1' stroke='%234ea1ff' stroke-width='1.5' stroke-linecap='round'/></svg>");
      background-repeat: no-repeat; background-position: right 16px center;
      padding-right: 40px; cursor: pointer;
    }
    .field-select option { background: #050b29; color: #e8eeff; }
    .field-locked { background: rgba(78, 161, 255, 0.06); color: #8aa6d8; cursor: not-allowed; border-color: rgba(78, 161, 255, 0.1); }
    .pan-input { font-family: 'Inter', monospace !important; letter-spacing: 2px; text-transform: uppercase; }

    /* Calendar */
    .cal-wrap { position: relative; }
    .cal-trigger {
      background: rgba(4, 10, 28, 0.7); border: 1px solid rgba(78, 161, 255, 0.18); border-radius: 10px;
      padding: 13px 16px; color: #e8eeff; font-family: 'Inter', sans-serif; font-size: 14px;
      width: 100%; cursor: pointer; display: flex; align-items: center; justify-content: space-between;
      transition: all 0.2s ease; text-align: left;
    }
    .cal-trigger:hover { border-color: rgba(78, 161, 255, 0.35); }
    .cal-trigger.open, .cal-trigger:focus {
      border-color: #4ea1ff;
      box-shadow: 0 0 0 3px rgba(78, 161, 255, 0.15), 0 0 20px rgba(78, 161, 255, 0.2);
      background: rgba(8, 18, 44, 0.85); outline: none;
    }
    .cal-trigger.error { border-color: #ff7a8a; box-shadow: 0 0 0 3px rgba(255, 122, 138, 0.12); }
    .cal-placeholder { color: #4a5d8a; }
    .cal-popover {
      position: absolute; top: calc(100% + 8px); left: 0; right: 0; z-index: 100;
      background: linear-gradient(180deg, rgba(12, 24, 56, 0.98) 0%, rgba(6, 14, 36, 0.98) 100%);
      border: 1px solid rgba(78, 161, 255, 0.3); border-radius: 14px; padding: 16px;
      box-shadow: 0 20px 60px rgba(0, 0, 0, 0.6), 0 0 40px rgba(78, 161, 255, 0.15);
      backdrop-filter: blur(20px); -webkit-backdrop-filter: blur(20px);
      min-width: 280px; animation: calOpen 0.18s ease-out;
    }
    @keyframes calOpen { from { opacity: 0; transform: translateY(-6px); } to { opacity: 1; transform: translateY(0); } }
    .cal-header { display: flex; align-items: center; justify-content: space-between; gap: 8px; margin-bottom: 12px; }
    .cal-nav {
      background: rgba(78, 161, 255, 0.08); border: 1px solid rgba(78, 161, 255, 0.2); border-radius: 8px;
      width: 30px; height: 30px; display: flex; align-items: center; justify-content: center;
      color: #4ea1ff; cursor: pointer; transition: all 0.15s ease; flex-shrink: 0;
    }
    .cal-nav:hover { background: rgba(78, 161, 255, 0.18); border-color: #4ea1ff; }
    .cal-title {
      background: transparent; border: none; color: #b9dcff;
      font-family: 'Orbitron', sans-serif; font-size: 13px; letter-spacing: 1.5px;
      font-weight: 600; cursor: pointer; padding: 6px 10px; border-radius: 6px;
      transition: background 0.15s ease; flex: 1; text-align: center;
    }
    .cal-title:hover { background: rgba(78, 161, 255, 0.1); }
    .cal-weekdays { display: grid; grid-template-columns: repeat(7, 1fr); gap: 2px; margin-bottom: 6px; }
    .cal-weekday { text-align: center; font-size: 10px; font-weight: 600; letter-spacing: 1px; color: #6892d4; padding: 6px 0; text-transform: uppercase; }
    .cal-days { display: grid; grid-template-columns: repeat(7, 1fr); gap: 2px; }
    .cal-day, .cal-day-empty { aspect-ratio: 1; display: flex; align-items: center; justify-content: center; font-size: 13px; font-family: 'Inter', sans-serif; }
    .cal-day-empty { visibility: hidden; }
    .cal-day { background: transparent; border: 1px solid transparent; border-radius: 8px; color: #c8d6f0; cursor: pointer; transition: all 0.12s ease; }
    .cal-day:hover { background: rgba(78, 161, 255, 0.15); border-color: rgba(78, 161, 255, 0.3); color: #ffffff; }
    .cal-day.today { color: #4ea1ff; font-weight: 700; border-color: rgba(78, 161, 255, 0.4); }
    .cal-day.selected {
      background: linear-gradient(135deg, #4ea1ff 0%, #2a6fd8 100%);
      color: white; font-weight: 700; border-color: transparent; box-shadow: 0 4px 14px rgba(78, 161, 255, 0.4);
    }
    .cal-footer { display: flex; justify-content: space-between; gap: 8px; margin-top: 12px; padding-top: 12px; border-top: 1px solid rgba(78, 161, 255, 0.12); }
    .cal-foot-btn {
      background: rgba(78, 161, 255, 0.1); border: 1px solid rgba(78, 161, 255, 0.25); color: #b9dcff;
      font-family: 'Inter', sans-serif; font-size: 11px; font-weight: 600; letter-spacing: 1px; text-transform: uppercase;
      padding: 7px 14px; border-radius: 7px; cursor: pointer; transition: all 0.15s ease;
    }
    .cal-foot-btn:hover { background: rgba(78, 161, 255, 0.2); border-color: #4ea1ff; }
    .cal-foot-clear { background: rgba(255, 122, 138, 0.06); border-color: rgba(255, 122, 138, 0.2); color: #ff9aa8; }
    .cal-foot-clear:hover { background: rgba(255, 122, 138, 0.14); border-color: #ff7a8a; }
    .cal-month-grid, .cal-year-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 6px; }
    .cal-month-btn, .cal-year-btn {
      background: rgba(78, 161, 255, 0.06); border: 1px solid rgba(78, 161, 255, 0.18); color: #c8d6f0;
      font-family: 'Inter', sans-serif; font-size: 13px; font-weight: 500; padding: 12px 8px;
      border-radius: 8px; cursor: pointer; transition: all 0.15s ease;
    }
    .cal-month-btn:hover, .cal-year-btn:hover { background: rgba(78, 161, 255, 0.15); border-color: #4ea1ff; color: #ffffff; }
    .cal-month-btn.selected, .cal-year-btn.selected {
      background: linear-gradient(135deg, #4ea1ff 0%, #2a6fd8 100%);
      color: white; border-color: transparent; font-weight: 700;
    }
    .cal-year-btn:disabled { opacity: 0.3; cursor: not-allowed; }

    /* Submit */
    .submit-row {
      display: flex; justify-content: flex-end; align-items: center; gap: 16px;
      margin-top: 12px; padding-top: 28px; border-top: 1px solid rgba(78, 161, 255, 0.15);
    }
    .submit-btn {
      position: relative; background: linear-gradient(135deg, #4ea1ff 0%, #2a6fd8 100%); color: white;
      border: none; padding: 16px 44px; font-family: 'Orbitron', sans-serif; font-size: 13px;
      font-weight: 700; letter-spacing: 4px; text-transform: uppercase; border-radius: 12px;
      cursor: pointer; transition: all 0.25s ease;
      box-shadow: 0 8px 30px rgba(78, 161, 255, 0.35), inset 0 1px 0 rgba(255, 255, 255, 0.2);
    }
    .submit-btn:hover:not(:disabled) { transform: translateY(-2px); box-shadow: 0 12px 40px rgba(78, 161, 255, 0.5); }
    .submit-btn:active { transform: translateY(0); }
    .submit-btn:disabled { opacity: 0.5; cursor: not-allowed; transform: none; }
    .submit-error {
      background: rgba(255, 122, 138, 0.08); border: 1px solid rgba(255, 122, 138, 0.3);
      color: #ff9aa8; padding: 14px 18px; border-radius: 10px; font-size: 13px; margin: 20px 0;
    }

    /* Phase screens */
    .phase-screen { text-align: center; padding: 80px 20px; }
    .phase-success-icon {
      width: 88px; height: 88px; margin: 0 auto 28px; border-radius: 50%;
      background: linear-gradient(135deg, #4ea1ff 0%, #2a6fd8 100%);
      display: flex; align-items: center; justify-content: center;
      box-shadow: 0 0 60px rgba(78, 161, 255, 0.6); animation: pop 0.5s cubic-bezier(0.34, 1.56, 0.64, 1);
    }
    @keyframes pop { 0% { transform: scale(0); } 100% { transform: scale(1); } }
    .phase-title { font-family: 'Orbitron', sans-serif; font-size: 24px; letter-spacing: 3px; color: #b9dcff; margin-bottom: 12px; }
    .phase-sub { color: #8aa6d8; font-size: 14px; max-width: 480px; margin: 0 auto; line-height: 1.6; }
  `;

  // ============================================================
  // RENDER
  // ============================================================
  if (phase === 'submitted') {
    return (
      <>
        <style>{styles}</style>
        <div className="lumzy-app">
          <div className="stars" />
          <div className="container">
            <div className="phase-screen">
              <div className="brand-stack brand-stack-sm">
                <img src={LUMZY_LOGO_URL} alt="Lumzy" className="brand-logo-sm" />
                <div className="brand-tagline brand-tagline-sm">Build Beyond Screens</div>
              </div>
              <div className="phase-success-icon">
                <svg width="40" height="40" viewBox="0 0 24 24" fill="none">
                  <path d="M5 12L10 17L19 7" stroke="white" strokeWidth="3" strokeLinecap="round" strokeLinejoin="round" />
                </svg>
              </div>
              <div className="phase-title">Welcome to Lumzy</div>
              <div className="phase-sub">
                Your onboarding details have been submitted successfully. The HR team has been notified and will reach out shortly with your Employee ID, work email, and next steps.
              </div>
            </div>
          </div>
        </div>
      </>
    );
  }

  return (
    <>
      <style>{styles}</style>
      <div className="lumzy-app">
        <div className="stars" />
        <div className="container">
          <div className="header">
            <div className="brand-stack">
              <img src={LUMZY_LOGO_URL} alt="Lumzy" className="brand-logo" />
              <div className="brand-tagline">Build Beyond Screens</div>
            </div>
          </div>

          <div className="heading-wrap">
            <div className="heading-eyebrow">— Welcome Aboard —</div>
            <div className="heading-title">Intern Onboarding Form</div>
            <div className="heading-sub">
              Please complete all fields below. Your Employee ID and work email will be assigned by HR after submission.
            </div>
          </div>

          {submitError && <div className="submit-error">{submitError}</div>}

          <form className="form-card" onSubmit={handleSubmit} noValidate>
            {/* Personal Info */}
            <div className="section">
              <div className="section-title">Personal Information</div>
              <div className="grid">
                <div className="field">
                  <label className="field-label">Full Name <span className="field-required">*</span></label>
                  <input className={`field-input ${errors.fullName ? 'error' : ''}`} type="text"
                    value={form.fullName} onChange={(e) => setField('fullName', e.target.value)}
                    onBlur={() => onBlur('fullName')} placeholder="e.g. Karthik Chyawan" />
                  {errors.fullName && <div className="field-error">{errors.fullName}</div>}
                </div>
                <div className="field">
                  <label className="field-label">Date of Birth <span className="field-required">*</span></label>
                  <CalendarPicker value={form.dob} onChange={(v) => setField('dob', v)} onBlur={() => onBlur('dob')}
                    error={!!errors.dob} defaultView="past20" minYear={1945} maxYear={new Date().getFullYear() - 15} />
                  {errors.dob && <div className="field-error">{errors.dob}</div>}
                </div>
                <div className="field">
                  <label className="field-label">Personal Email <span className="field-required">*</span></label>
                  <input className={`field-input ${errors.personalEmail ? 'error' : ''}`} type="email"
                    value={form.personalEmail} onChange={(e) => setField('personalEmail', e.target.value)}
                    onBlur={() => onBlur('personalEmail')} placeholder="you@gmail.com" />
                  {errors.personalEmail && <div className="field-error">{errors.personalEmail}</div>}
                </div>
                <div className="field">
                  <label className="field-label">T-Shirt Size <span className="field-required">*</span></label>
                  <select className={`field-select ${errors.tshirtSize ? 'error' : ''}`}
                    value={form.tshirtSize} onChange={(e) => setField('tshirtSize', e.target.value)}
                    onBlur={() => onBlur('tshirtSize')}>
                    <option value="">Select size</option>
                    {TSHIRT_SIZES.map((s) => <option key={s} value={s}>{s}</option>)}
                  </select>
                  {errors.tshirtSize && <div className="field-error">{errors.tshirtSize}</div>}
                </div>
                <div className="field">
                  <label className="field-label">Phone Number <span className="field-required">*</span></label>
                  <input className={`field-input ${errors.phoneNumber ? 'error' : ''}`} type="tel"
                    value={form.phoneNumber} onChange={(e) => setField('phoneNumber', e.target.value)}
                    onBlur={() => onBlur('phoneNumber')} placeholder="10-digit mobile number" />
                  {errors.phoneNumber && <div className="field-error">{errors.phoneNumber}</div>}
                </div>
                <div className="field">
                  <label className="field-label">Alternate Phone <span className="field-required">*</span></label>
                  <input className={`field-input ${errors.alternatePhone ? 'error' : ''}`} type="tel"
                    value={form.alternatePhone} onChange={(e) => setField('alternatePhone', e.target.value)}
                    onBlur={() => onBlur('alternatePhone')} placeholder="Parent / guardian contact" />
                  {errors.alternatePhone && <div className="field-error">{errors.alternatePhone}</div>}
                </div>
              </div>
            </div>

            {/* Role */}
            <div className="section">
              <div className="section-title">Role & Assignment</div>
              <div className="grid">
                <div className="field">
                  <label className="field-label">Department <span className="field-required">*</span></label>
                  <select className={`field-select ${errors.department ? 'error' : ''}`}
                    value={form.department} onChange={(e) => setField('department', e.target.value)}
                    onBlur={() => onBlur('department')}>
                    <option value="">Select department</option>
                    {DEPARTMENTS.map((d) => <option key={d} value={d}>{d}</option>)}
                  </select>
                  {errors.department && <div className="field-error">{errors.department}</div>}
                </div>
                <div className="field">
                  <label className="field-label">Role / Title <span className="field-required">*</span></label>
                  <input className={`field-input ${errors.roleTitle ? 'error' : ''}`} type="text"
                    value={form.roleTitle} onChange={(e) => setField('roleTitle', e.target.value)}
                    onBlur={() => onBlur('roleTitle')} placeholder="e.g. 3D Artist Intern" />
                  {errors.roleTitle && <div className="field-error">{errors.roleTitle}</div>}
                </div>
                <div className="field">
                  <label className="field-label">Employment Type</label>
                  <input className="field-input field-locked" type="text" value="Intern" disabled readOnly />
                  <div className="field-help">Locked — this form is for interns only</div>
                </div>
                <div className="field">
                  <label className="field-label">Date of Joining <span className="field-required">*</span></label>
                  <CalendarPicker value={form.dateOfJoining} onChange={(v) => setField('dateOfJoining', v)}
                    onBlur={() => onBlur('dateOfJoining')} error={!!errors.dateOfJoining}
                    defaultView="today" minYear={2020} maxYear={new Date().getFullYear() + 2} />
                  {errors.dateOfJoining && <div className="field-error">{errors.dateOfJoining}</div>}
                </div>
                <div className="field">
                  <label className="field-label">Manager <span className="field-required">*</span></label>
                  <select className={`field-select ${errors.managerName ? 'error' : ''}`}
                    value={form.managerName} onChange={(e) => setField('managerName', e.target.value)}
                    onBlur={() => onBlur('managerName')}>
                    <option value="">Select manager</option>
                    {Object.keys(MANAGERS).map((m) => <option key={m} value={m}>{m}</option>)}
                  </select>
                  {errors.managerName && <div className="field-error">{errors.managerName}</div>}
                </div>
                <div className="field">
                  <label className="field-label">Manager Email</label>
                  <input className="field-input field-locked" type="text"
                    value={MANAGERS[form.managerName] || ''} disabled readOnly placeholder="Auto-filled from manager" />
                  <div className="field-help">Auto-selected based on manager</div>
                </div>
                <div className="field grid-full">
                  <label className="field-label">Work Location <span className="field-required">*</span></label>
                  <select className={`field-select ${errors.workLocation ? 'error' : ''}`}
                    value={form.workLocation} onChange={(e) => setField('workLocation', e.target.value)}
                    onBlur={() => onBlur('workLocation')}>
                    <option value="">Select work location</option>
                    {WORK_LOCATIONS.map((w) => <option key={w} value={w}>{w}</option>)}
                  </select>
                  {errors.workLocation && <div className="field-error">{errors.workLocation}</div>}
                </div>
              </div>
            </div>

            {/* Address */}
            <div className="section">
              <div className="section-title">Address</div>
              <div className="grid">
                <div className="field grid-full">
                  <label className="field-label">Address Line 1 <span className="field-required">*</span></label>
                  <input className={`field-input ${errors.addressLine1 ? 'error' : ''}`} type="text"
                    value={form.addressLine1} onChange={(e) => setField('addressLine1', e.target.value)}
                    onBlur={() => onBlur('addressLine1')} placeholder="House/flat number, building name" />
                  {errors.addressLine1 && <div className="field-error">{errors.addressLine1}</div>}
                </div>
                <div className="field grid-full">
                  <label className="field-label">Address Line 2 <span className="field-required">*</span></label>
                  <input className={`field-input ${errors.addressLine2 ? 'error' : ''}`} type="text"
                    value={form.addressLine2} onChange={(e) => setField('addressLine2', e.target.value)}
                    onBlur={() => onBlur('addressLine2')} placeholder="Street, area, locality" />
                  {errors.addressLine2 && <div className="field-error">{errors.addressLine2}</div>}
                </div>
                <div className="field">
                  <label className="field-label">City <span className="field-required">*</span></label>
                  <input className={`field-input ${errors.city ? 'error' : ''}`} type="text"
                    value={form.city} onChange={(e) => setField('city', e.target.value)}
                    onBlur={() => onBlur('city')} placeholder="e.g. Greater Noida" />
                  {errors.city && <div className="field-error">{errors.city}</div>}
                </div>
                <div className="field">
                  <label className="field-label">State <span className="field-required">*</span></label>
                  <input className={`field-input ${errors.state ? 'error' : ''}`} type="text"
                    value={form.state} onChange={(e) => setField('state', e.target.value)}
                    onBlur={() => onBlur('state')} placeholder="e.g. Uttar Pradesh" />
                  {errors.state && <div className="field-error">{errors.state}</div>}
                </div>
                <div className="field">
                  <label className="field-label">Pincode <span className="field-required">*</span></label>
                  <input className={`field-input ${errors.pincode ? 'error' : ''}`} type="text"
                    value={form.pincode} onChange={(e) => setField('pincode', e.target.value)}
                    onBlur={() => onBlur('pincode')} placeholder="6-digit pincode" />
                  {errors.pincode && <div className="field-error">{errors.pincode}</div>}
                </div>
                <div className="field">
                  <label className="field-label">Country <span className="field-required">*</span></label>
                  <input className={`field-input ${errors.country ? 'error' : ''}`} type="text"
                    value={form.country} onChange={(e) => setField('country', e.target.value)}
                    onBlur={() => onBlur('country')} />
                  {errors.country && <div className="field-error">{errors.country}</div>}
                </div>
                <div className="field grid-full">
                  <label className="field-label">Address Type <span className="field-required">*</span></label>
                  <select className={`field-select ${errors.addressType ? 'error' : ''}`}
                    value={form.addressType} onChange={(e) => setField('addressType', e.target.value)}
                    onBlur={() => onBlur('addressType')}>
                    <option value="">Select address type</option>
                    {ADDRESS_TYPES.map((a) => <option key={a} value={a}>{a}</option>)}
                  </select>
                  {errors.addressType && <div className="field-error">{errors.addressType}</div>}
                </div>
              </div>
            </div>

            {/* Identity */}
            <div className="section">
              <div className="section-title">Identity Documents</div>
              <div className="grid">
                <div className="field">
                  <label className="field-label">Aadhar Number <span className="field-required">*</span></label>
                  <input className={`field-input ${errors.aadharNumber ? 'error' : ''}`} type="text" inputMode="numeric"
                    value={form.aadharNumber}
                    onChange={(e) => {
                      const raw = e.target.value.replace(/[^\d]/g, '').slice(0, 12);
                      const formatted = raw.replace(/(\d{4})(?=\d)/g, '$1 ');
                      setField('aadharNumber', formatted);
                    }}
                    onBlur={() => onBlur('aadharNumber')} placeholder="XXXX XXXX XXXX" maxLength={14} />
                  {errors.aadharNumber && <div className="field-error">{errors.aadharNumber}</div>}
                  {!errors.aadharNumber && <div className="field-help">12-digit number from your Aadhar card</div>}
                </div>
                <div className="field">
                  <label className="field-label">PAN Number <span className="field-required">*</span></label>
                  <input className={`field-input pan-input ${errors.panNumber ? 'error' : ''}`} type="text"
                    value={form.panNumber}
                    onChange={(e) => setField('panNumber', e.target.value.toUpperCase().slice(0, 10))}
                    onBlur={() => onBlur('panNumber')} placeholder="ABCDE1234F" maxLength={10} />
                  {errors.panNumber && <div className="field-error">{errors.panNumber}</div>}
                  {!errors.panNumber && <div className="field-help">Format: 5 letters, 4 digits, 1 letter</div>}
                </div>
              </div>
            </div>

            <div className="submit-row">
              <button type="submit" className="submit-btn" disabled={phase === 'submitting'}>
                {phase === 'submitting' ? 'Submitting…' : 'Submit Onboarding'}
              </button>
            </div>
          </form>
        </div>
      </div>
    </>
  );
}
