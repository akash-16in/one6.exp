import { useEffect, useMemo, useRef, useState, type ChangeEvent } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  Download,
  FileCheck2,
  ImagePlus,
  Loader2,
  RotateCcw,
  Sparkles,
  UserCheck,
  X,
} from 'lucide-react';
import {
  REPORT_ACTIVITIES,
  downloadDocxBytes,
  type ActivityPhotoInputs,
} from '../lib/docxActivityReport';
import { generateStandardAicteReportDocx } from '../lib/standardReportBuilder';

function createEmptyPhotos(): ActivityPhotoInputs {
  const initial: ActivityPhotoInputs = {};
  for (const act of REPORT_ACTIVITIES) {
    initial[act.id] = [null, null];
  }
  return initial;
}

const ACCEPTED_IMAGE_TYPES = ['image/jpeg', 'image/jpg', 'image/png'];

function isValidImageFile(file: File): boolean {
  const extOk = /\.(jpe?g|png)$/i.test(file.name);
  const mimeOk = ACCEPTED_IMAGE_TYPES.includes(file.type);
  return extOk || mimeOk;
}

interface PhotoSlotBoxProps {
  label: string;
  file: File | null;
  onSelect: (file: File) => void;
  onClear: () => void;
}

function PhotoSlotBox({ label, file, onSelect, onClear }: PhotoSlotBoxProps) {
  const inputRef = useRef<HTMLInputElement | null>(null);
  const [previewUrl, setPreviewUrl] = useState<string | null>(null);

  useEffect(() => {
    if (!file) {
      setPreviewUrl(null);
      return;
    }
    const url = URL.createObjectURL(file);
    setPreviewUrl(url);
    return () => URL.revokeObjectURL(url);
  }, [file]);

  const handleChange = (e: ChangeEvent<HTMLInputElement>) => {
    const selected = e.target.files?.[0];
    if (selected) {
      onSelect(selected);
    }
    e.target.value = '';
  };

  return (
    <div className="relative flex flex-col">
      <input
        ref={inputRef}
        type="file"
        accept=".jpg,.jpeg,.png,image/jpeg,image/png"
        onChange={handleChange}
        className="hidden"
      />

      {!file || !previewUrl ? (
        <button
          type="button"
          onClick={() => inputRef.current?.click()}
          className="flex h-36 w-full flex-col items-center justify-center gap-2 rounded-xl border-2 border-dashed border-slate-300 bg-slate-50/70 p-3 text-center transition-colors hover:border-indigo-400 hover:bg-indigo-50/40"
        >
          <ImagePlus className="h-6 w-6 text-indigo-500" />
          <span className="text-xs font-semibold text-slate-700">{label}</span>
          <span className="text-[11px] text-slate-400">JPG, JPEG or PNG</span>
        </button>
      ) : (
        <div className="group relative h-36 w-full overflow-hidden rounded-xl border border-indigo-200 bg-slate-100">
          <img
            src={previewUrl}
            alt={label}
            className="h-full w-full object-cover"
          />
          <div className="absolute inset-x-0 bottom-0 flex items-center justify-between bg-slate-900/70 px-2.5 py-1.5 text-[11px] text-white backdrop-blur-xs">
            <span className="truncate font-medium">{file.name}</span>
            <button
              type="button"
              onClick={onClear}
              className="ml-2 rounded p-0.5 text-slate-200 hover:bg-white/20 hover:text-white"
              aria-label={`Remove ${label}`}
            >
              <X className="h-3.5 w-3.5" />
            </button>
          </div>
        </div>
      )}
    </div>
  );
}

export function DocxActivityReportSection() {
  const [studentName, setStudentName] = useState('');
  const [usn, setUsn] = useState('');
  const [photos, setPhotos] = useState<ActivityPhotoInputs>(() => createEmptyPhotos());

  const [isGenerating, setIsGenerating] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [successMsg, setSuccessMsg] = useState<string | null>(null);

  const uploadedPhotoCount = useMemo(() => {
    let count = 0;
    for (const act of REPORT_ACTIVITIES) {
      const pair = photos[act.id];
      if (pair?.[0]) count += 1;
      if (pair?.[1]) count += 1;
    }
    return count;
  }, [photos]);

  const handlePhotoChange = (activityId: string, slotIdx: 0 | 1, file: File) => {
    setError(null);
    if (!isValidImageFile(file)) {
      setError('Please upload photographs in JPG, JPEG, or PNG format only.');
      return;
    }
    setPhotos((prev) => {
      const current = prev[activityId] ?? [null, null];
      const updated: [File | null, File | null] = [current[0], current[1]];
      updated[slotIdx] = file;
      return { ...prev, [activityId]: updated };
    });
  };

  const handlePhotoClear = (activityId: string, slotIdx: 0 | 1) => {
    setPhotos((prev) => {
      const current = prev[activityId] ?? [null, null];
      const updated: [File | null, File | null] = [current[0], current[1]];
      updated[slotIdx] = null;
      return { ...prev, [activityId]: updated };
    });
  };

  const handleReset = () => {
    setStudentName('');
    setUsn('');
    setPhotos(createEmptyPhotos());
    setError(null);
    setSuccessMsg(null);
  };

  const handleGenerate = async () => {
    setError(null);
    setSuccessMsg(null);

    if (!studentName.trim() || !usn.trim()) {
      setError('Please enter both Student Name and USN before generating the DOCX.');
      return;
    }

    if (uploadedPhotoCount < 10) {
      setError(
        `Please upload all 10 activity photographs (currently ${uploadedPhotoCount}/10 uploaded).`,
      );
      return;
    }

    setIsGenerating(true);
    try {
      const { docxBytes, outputFileName } = await generateStandardAicteReportDocx({
        studentName,
        usn,
        photos,
      });
      downloadDocxBytes(docxBytes, outputFileName);
      setSuccessMsg(
        `Generated and downloaded "${outputFileName}" using the standard BKIT AICTE reference template.`,
      );
    } catch (err) {
      setError(
        err instanceof Error ? err.message : 'Failed to generate customized DOCX.',
      );
    } finally {
      setIsGenerating(false);
    }
  };

  return (
    <section
      aria-label="AICTE Activity Report Generator"
      className="rounded-2xl border border-purple-200/80 bg-white p-6 shadow-xs"
    >
      {/* Header */}
      <div className="mb-5 flex flex-col justify-between gap-3 sm:flex-row sm:items-center">
        <div className="flex items-center gap-3.5">
          <div className="flex h-11 w-11 shrink-0 items-center justify-center rounded-2xl bg-gradient-to-br from-purple-600 to-indigo-600 text-white shadow-sm">
            <FileCheck2 className="h-6 w-6" />
          </div>
          <div>
            <h2 className="text-lg font-bold text-slate-900">
              AICTE Activity Report Generator (Standard Reference)
            </h2>
            <p className="text-xs text-slate-500 sm:text-sm">
              Built-in BKIT AICTE Activity Points Programme template (2026–2027). Enter your
              details and upload 10 activity photos to download your report.
            </p>
          </div>
        </div>

        <button
          type="button"
          onClick={handleReset}
          className="inline-flex w-fit items-center gap-1.5 rounded-xl border border-slate-200 bg-white px-3.5 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-50"
        >
          <RotateCcw className="h-3.5 w-3.5" />
          Reset Form
        </button>
      </div>

      {/* Standard Reference Active Banner */}
      <div className="mb-5 flex items-center gap-2.5 rounded-xl border border-indigo-100 bg-indigo-50/60 px-4 py-2.5 text-xs font-medium text-indigo-900">
        <CheckCircle2 className="h-4 w-4 shrink-0 text-emerald-600" />
        <span>
          Standard Reference Loaded: <strong>BKIT CSE (DS) AICTE Activity Points Report</strong>{' '}
          • Cover, Certificate, Declaration, Acknowledgments, Abstract, Index, Chapters 1–5
        </span>
      </div>

      {error && (
        <div
          role="alert"
          className="mb-4 flex items-start gap-2.5 rounded-xl border border-rose-200 bg-rose-50 px-4 py-3 text-sm text-rose-800"
        >
          <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-rose-600" />
          <span>{error}</span>
        </div>
      )}

      {successMsg && (
        <div
          role="status"
          className="mb-4 flex items-center gap-2.5 rounded-xl border border-emerald-200 bg-emerald-50 px-4 py-3 text-sm font-medium text-emerald-800"
        >
          <Sparkles className="h-4 w-4 shrink-0 text-emerald-600" />
          <span>{successMsg}</span>
        </div>
      )}

      <div className="space-y-6">
        {/* Personal Info Inputs (Initial 4 Pages) */}
        <div className="rounded-xl border border-slate-200 bg-slate-50/50 p-5">
          <div className="mb-3 flex items-center gap-2">
            <UserCheck className="h-4 w-4 text-indigo-600" />
            <h3 className="text-sm font-bold text-slate-900">
              Personal Information (Initial 4 Pages)
            </h3>
          </div>
          <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
            <div>
              <label
                htmlFor="student-name-input"
                className="mb-1.5 block text-xs font-semibold text-slate-700"
              >
                Student Name
              </label>
              <input
                id="student-name-input"
                type="text"
                value={studentName}
                onChange={(e) => setStudentName(e.target.value)}
                placeholder="Enter full student name"
                className="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-2.5 text-sm text-slate-900 outline-none focus:border-indigo-500 focus:ring-2 focus:ring-indigo-100"
              />
            </div>

            <div>
              <label
                htmlFor="student-usn-input"
                className="mb-1.5 block text-xs font-semibold text-slate-700"
              >
                USN (University Seat Number)
              </label>
              <input
                id="student-usn-input"
                type="text"
                value={usn}
                onChange={(e) => setUsn(e.target.value)}
                placeholder="e.g. 3BK22CD001"
                className="w-full rounded-xl border border-slate-200 bg-white px-3.5 py-2.5 text-sm uppercase text-slate-900 outline-none focus:border-indigo-500 focus:ring-2 focus:ring-indigo-100"
              />
            </div>
          </div>
        </div>

        {/* Activity Photographs Upload (10 Photos Total) */}
        <div className="space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h3 className="text-sm font-bold text-slate-900">
                Activity Photographs (2 Photos per Activity • 10 Total)
              </h3>
              <p className="text-xs text-slate-500">
                Each activity has 2 reserved bordered image boxes. Photos are proportionally
                center-cropped and resized to fit cleanly.
              </p>
            </div>
            <span
              className={`rounded-full px-3 py-1 text-xs font-bold ${
                uploadedPhotoCount === 10
                  ? 'bg-emerald-100 text-emerald-700'
                  : 'bg-indigo-100 text-indigo-700'
              }`}
            >
              {uploadedPhotoCount} / 10 Photos Uploaded
            </span>
          </div>

          <div className="grid grid-cols-1 gap-4 md:grid-cols-2">
            {REPORT_ACTIVITIES.map((act) => {
              const pair = photos[act.id] ?? [null, null];

              return (
                <div
                  key={act.id}
                  className="rounded-xl border border-slate-200 bg-white p-4 shadow-2xs"
                >
                  <div className="mb-3 flex items-start justify-between gap-2">
                    <div>
                      <span className="inline-block rounded-md bg-indigo-50 px-2 py-0.5 text-[11px] font-bold text-indigo-700">
                        {act.pageLabel}
                      </span>
                      <h4 className="mt-1 text-sm font-bold text-slate-900">{act.name}</h4>
                    </div>
                    <span className="shrink-0 rounded-full bg-emerald-50 px-2 py-0.5 text-[10px] font-semibold text-emerald-700">
                      2 image boxes
                    </span>
                  </div>

                  <div className="grid grid-cols-2 gap-3">
                    <PhotoSlotBox
                      label="Photo 1"
                      file={pair[0]}
                      onSelect={(f) => handlePhotoChange(act.id, 0, f)}
                      onClear={() => handlePhotoClear(act.id, 0)}
                    />
                    <PhotoSlotBox
                      label="Photo 2"
                      file={pair[1]}
                      onSelect={(f) => handlePhotoChange(act.id, 1, f)}
                      onClear={() => handlePhotoClear(act.id, 1)}
                    />
                  </div>
                </div>
              );
            })}
          </div>
        </div>

        {/* Generate & Download Action */}
        <div className="flex flex-col items-stretch justify-between gap-3 border-t border-slate-200 pt-5 sm:flex-row sm:items-center">
          <p className="text-xs text-slate-500">
            Generates a ready-to-convert .docx report with your Name, USN, and all 10 photos.
          </p>
          <button
            type="button"
            disabled={isGenerating}
            onClick={() => void handleGenerate()}
            className="inline-flex items-center justify-center gap-2 rounded-xl bg-gradient-to-r from-purple-600 to-indigo-600 px-6 py-3 text-sm font-semibold text-white shadow-md shadow-indigo-200/70 transition-all hover:from-purple-700 hover:to-indigo-700 disabled:opacity-50"
          >
            {isGenerating ? (
              <Loader2 className="h-4 w-4 animate-spin" />
            ) : (
              <Download className="h-4 w-4" />
            )}
            {isGenerating ? 'Generating DOCX...' : 'Generate & Download Customized DOCX'}
          </button>
        </div>
      </div>
    </section>
  );
}
