// Stopping the macro recorder: the steps open in the macro editor as clean
// JavaScript, with the same steps ready in Python on the Python tab.

import { useStore } from '../../store/store';
import { useUi } from '../../store/ui';
import { dateStamp } from '../common';
import { recordedJs, recordedPython } from '../../macros/recorded';

export function finishRecording() {
  const rec = useStore.getState().stopRecording();
  const when = dateStamp(Date.now());
  useUi.getState().open('macros', rec
    ? { code: recordedJs(rec.steps, rec.startSheet, when), python: recordedPython(rec.steps, rec.startSheet, when), recorded: true }
    : { code: '' });
}
