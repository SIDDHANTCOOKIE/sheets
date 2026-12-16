import { useState } from "react";
import { CloudUpload } from "lucide-react";
import { openUploadChoice, setOpenUploadChoice } from "../lib/storage/cloudSync";
import { cx } from "../lib/utils";

/**
 * Desktop: the "also upload to my storage servers" switch offered with Open file. The choice is remembered on this
 * device and read with openUploadChoice() when a file opens (by the dialog, a double-click or a drop).
 */
export function CloudUploadToggle({ compact, onChange }: { compact?: boolean; onChange?: (on: boolean) => void }) {
  const [on, setOn] = useState(openUploadChoice);
  return (
    <label
      className={cx("cloud-toggle", on && "is-on", compact && "is-compact")}
      title="Opened files stay edited on this computer. With this on, each one is also uploaded to your storage servers after it opens and after every save, so it's backed up and opens on your other devices."
    >
      <input
        type="checkbox"
        role="switch"
        checked={on}
        onChange={(event) => {
          setOn(event.target.checked);
          setOpenUploadChoice(event.target.checked);
          onChange?.(event.target.checked);
        }}
      />
      <span className="cloud-toggle-track" aria-hidden="true">
        <span className="cloud-toggle-thumb" />
      </span>
      <span className="cloud-toggle-text">
        <span className="cloud-toggle-label">
          <CloudUpload size={13} /> Also upload to my servers
        </span>
        {!compact && <span className="cloud-toggle-hint">Backed up and kept in sync on every save</span>}
      </span>
    </label>
  );
}
