export type ThemeMode = 'system' | 'light' | 'dark';

export interface ThemeSelectorProps {
  value: ThemeMode;
  onChange: (mode: ThemeMode) => void;
  ariaLabel?: string;
}

export function ThemeSelector({
  value,
  onChange,
  ariaLabel = 'Color theme',
}: ThemeSelectorProps) {
  return (
    <div className="mcr-ui-theme-switch" role="group" aria-label={ariaLabel}>
      {(['system', 'light', 'dark'] as const).map((mode) => (
        <button
          key={mode}
          type="button"
          className="mcr-ui-theme-btn"
          aria-pressed={value === mode}
          onClick={() => onChange(mode)}
        >
          {mode === 'system' ? 'Auto' : mode === 'light' ? 'Light' : 'Dark'}
        </button>
      ))}
    </div>
  );
}
