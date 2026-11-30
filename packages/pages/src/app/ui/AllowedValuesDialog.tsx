import { Checkbox, Dialog, FormControl, Stack, Textarea } from '@primer/react';
import { useCallback, useRef, useState } from 'react';
import type { ChangeEvent, RefObject } from 'react';

type AllowedValuesDialogProps = {
  /** Whether the cells can be empty, initially. */
  initialAllowEmpty: boolean;
  /** Whether the selected cells have allowed values to remove. */
  canRemove: boolean;
  /** Allowed values to edit, one per line, excluding the empty value. */
  initialText: string;
  /** Called when the dialog is dismissed without changes. */
  onClose: () => void;
  /** Called to remove allowed values from the selected cells, so they can be edited freely again. */
  onRemove: () => void;
  /** Called with the allowed values, one per line, and whether the cells can be empty. */
  onSave: (text: string, allowEmpty: boolean) => void;
  /** Where focus goes after the dialog closes, i.e. the grid. */
  returnFocusRef: RefObject<HTMLElement | null>;
  /** Selected cells, e.g. `A1:B2`. */
  target: string;
};

/**
 * Edits the allowed values of the selected cells, one value per line. Lines are trimmed and empty lines are ignored, so
 * a checkbox allows the cells to be empty. Saving no values removes them.
 */
function AllowedValuesDialog({
  canRemove,
  initialAllowEmpty,
  initialText,
  onClose,
  onRemove,
  onSave,
  returnFocusRef,
  target
}: AllowedValuesDialogProps) {
  const [allowEmpty, setAllowEmpty] = useState(initialAllowEmpty);
  const [text, setText] = useState(initialText);
  const textareaRef = useRef<HTMLTextAreaElement>(null);

  const handleAllowEmptyChange = useCallback(
    (event: ChangeEvent<HTMLInputElement>) => setAllowEmpty(event.currentTarget.checked),
    []
  );
  const handleChange = useCallback((event: ChangeEvent<HTMLTextAreaElement>) => setText(event.currentTarget.value), []);

  return (
    <Dialog
      footerButtons={[
        { buttonType: 'danger', content: 'Remove', disabled: !canRemove, onClick: onRemove },
        { buttonType: 'default', content: 'Cancel', onClick: onClose },
        { buttonType: 'primary', content: 'Save', onClick: () => onSave(text, allowEmpty) }
      ]}
      initialFocusRef={textareaRef}
      onClose={onClose}
      returnFocusRef={returnFocusRef}
      subtitle={`Restrict ${target} to one of these values, picked from a dropdown.`}
      title="Allowed values"
    >
      <Stack gap="normal">
        <FormControl>
          <FormControl.Label>Values</FormControl.Label>
          <FormControl.Caption>
            One value per line. Save with no values, or remove, to allow any value.
          </FormControl.Caption>
          <Textarea block onChange={handleChange} ref={textareaRef} resize="vertical" rows={8} value={text} />
        </FormControl>
        <FormControl>
          <Checkbox checked={allowEmpty} onChange={handleAllowEmptyChange} />
          <FormControl.Label>Allow empty value</FormControl.Label>
          <FormControl.Caption>The cell can be left empty, or emptied from the dropdown.</FormControl.Caption>
        </FormControl>
      </Stack>
    </Dialog>
  );
}

export { AllowedValuesDialog, type AllowedValuesDialogProps };
