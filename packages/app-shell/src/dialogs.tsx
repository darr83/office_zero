import { Logo } from '@office-zero/design-system';
import {
  AUTOSAVE_CHOICES,
  type Preferences,
  type ThemePreference,
} from '@office-zero/shared-services';
import { Dialog } from '@office-zero/ui';

const THEME_CHOICES: readonly { value: ThemePreference; label: string }[] = [
  { value: 'system', label: 'Match Windows' },
  { value: 'light', label: 'Light' },
  { value: 'dark', label: 'Dark' },
];

function intervalLabel(seconds: number): string {
  if (seconds < 60) return `Every ${seconds} seconds`;
  const minutes = seconds / 60;
  return minutes === 1 ? 'Every minute' : `Every ${minutes} minutes`;
}

export interface SettingsDialogProps {
  preferences: Preferences;
  onChange: (change: Partial<Preferences>) => void;
  onClose: () => void;
}

/** Settings that exist today. Each one takes effect as soon as it is changed. */
export function SettingsDialog({ preferences, onChange, onClose }: SettingsDialogProps) {
  return (
    <Dialog
      title="Settings"
      onClose={onClose}
      footer={
        <button type="button" className="oz-button oz-button-primary" onClick={onClose}>
          Done
        </button>
      }
    >
      <fieldset className="oz-settings-group">
        <legend>Theme</legend>
        <div className="oz-settings-choices">
          {THEME_CHOICES.map((choice) => (
            <label key={choice.value} className="oz-settings-choice">
              <input
                type="radio"
                name="oz-theme"
                value={choice.value}
                checked={preferences.theme === choice.value}
                onChange={() => onChange({ theme: choice.value })}
              />
              {choice.label}
            </label>
          ))}
        </div>
      </fieldset>

      <div className="oz-settings-group">
        <label htmlFor="oz-autosave">Save recovery information</label>
        <select
          id="oz-autosave"
          value={preferences.autosaveSeconds}
          onChange={(event) => onChange({ autosaveSeconds: Number(event.target.value) })}
        >
          {AUTOSAVE_CHOICES.map((seconds) => (
            <option key={seconds} value={seconds}>
              {intervalLabel(seconds)}
            </option>
          ))}
        </select>
        <p className="oz-settings-help">
          Office Zero remembers which documents are open so it can reopen them if it closes
          unexpectedly. Recovery information is kept separately and never written over your files.
        </p>
      </div>

      <div className="oz-settings-group">
        <h3>Privacy</h3>
        <p className="oz-settings-help">
          Office Zero does not collect or send any information. Crash reports are off, and this
          version has no way to send one.
        </p>
      </div>
    </Dialog>
  );
}

export interface AboutDialogProps {
  version: string;
  onClose: () => void;
}

export function AboutDialog({ version, onClose }: AboutDialogProps) {
  return (
    <Dialog
      title="About Office Zero"
      onClose={onClose}
      footer={
        <button type="button" className="oz-button oz-button-primary" onClick={onClose}>
          Close
        </button>
      }
    >
      <div className="oz-about-head">
        <Logo size={48} />
        <div>
          <p className="oz-about-name">
            Office <strong>Zero</strong>
          </p>
          <p className="oz-settings-help" data-selectable>
            Version {version}
          </p>
        </div>
      </div>
      <p>
        A free, open-source office suite. This is an early version: it creates, opens and saves
        Word, Excel and PowerPoint files, and the editors are still being built.
      </p>
      <p className="oz-settings-help" data-selectable>
        Released under the Mozilla Public License 2.0. Source code and the list of what works today:
        github.com/darr83/office_zero
      </p>
      <p className="oz-settings-help">
        Office Zero is an independent project. It is not made by, or connected with, Microsoft.
        Word, Excel and PowerPoint are trademarks of Microsoft.
      </p>
    </Dialog>
  );
}

export interface UnsavedDialogProps {
  title: string;
  onChoose: (choice: 'save' | 'discard' | 'cancel') => void;
}

/** Asked before a document with unsaved changes is closed. */
export function UnsavedDialog({ title, onChoose }: UnsavedDialogProps) {
  return (
    <Dialog
      title="Save your changes?"
      onClose={() => onChoose('cancel')}
      footer={
        <>
          <button type="button" className="oz-button" onClick={() => onChoose('cancel')}>
            Cancel
          </button>
          <button type="button" className="oz-button" onClick={() => onChoose('discard')}>
            Don’t save
          </button>
          <button
            type="button"
            className="oz-button oz-button-primary"
            onClick={() => onChoose('save')}
          >
            Save
          </button>
        </>
      }
    >
      <p>{title} has changes that are not saved. If you don’t save them, they will be lost.</p>
    </Dialog>
  );
}
