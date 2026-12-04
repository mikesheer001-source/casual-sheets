/**
 * Copyright 2026 Casual Office
 *
 * Licensed under the Apache License, Version 2.0 (the "License");
 * you may not use this file except in compliance with the License.
 * You may obtain a copy of the License at
 *
 *     http://www.apache.org/licenses/LICENSE-2.0
 *
 * Unless required by applicable law or agreed to in writing, software
 * distributed under the License is distributed on an "AS IS" BASIS,
 * WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
 * See the License for the specific language governing permissions and
 * limitations under the License.
 */

import { getDisplayValueFromCell } from '@univerjs/core';
import { useEffect, useRef, useState } from 'react';
import { useUniverAPI } from '../use-univer';
import { Tooltip } from './Tooltip';
import { useToast } from './toast/toast-context';

export function ReadCellButton({ disabled }: { disabled: boolean }) {
  const api = useUniverAPI();
  const toast = useToast();
  const utteranceRef = useRef<SpeechSynthesisUtterance | null>(null);
  const [reading, setReading] = useState(false);
  const speech = typeof window !== 'undefined' ? window.speechSynthesis : undefined;
  const supported = !!speech && typeof SpeechSynthesisUtterance === 'function';
  const label = reading ? 'Stop reading' : 'Read cell aloud';

  useEffect(
    () => () => {
      if (!utteranceRef.current) return;
      utteranceRef.current = null;
      speech?.cancel();
    },
    [speech],
  );

  const readCell = () => {
    if (!supported) return;
    if (utteranceRef.current) {
      utteranceRef.current = null;
      speech.cancel();
      setReading(false);
      return;
    }

    const sheet = api?.getActiveWorkbook()?.getActiveSheet();
    const cell = sheet?.getSelection()?.getCurrentCell();
    const range = cell ? sheet?.getRange(cell.actualRow, cell.actualColumn) : sheet?.getActiveRange();
    const text = getDisplayValueFromCell(range?.getCellData()).trim();
    if (!text) {
      toast.info('This cell is empty', { skipActivityLog: true });
      return;
    }

    // Short utterances keep long cells readable in browsers with speech length limits.
    const chunks = text.replace(/\s+/gu, ' ').match(/.{1,180}(?= |$)|.{1,180}/gu) ?? [];
    const play = (index: number) => {
      const utterance = new SpeechSynthesisUtterance(chunks[index].trim());
      utteranceRef.current = utterance;
      utterance.onend = () => {
        if (utteranceRef.current !== utterance) return;
        if (index + 1 < chunks.length) {
          play(index + 1);
        } else {
          utteranceRef.current = null;
          setReading(false);
        }
      };
      utterance.onerror = () => {
        if (utteranceRef.current !== utterance) return;
        utteranceRef.current = null;
        setReading(false);
        toast.error('Could not read this cell aloud', { skipActivityLog: true });
      };
      speech.speak(utterance);
    };

    setReading(true);
    play(0);
  };

  return (
    <Tooltip label={supported ? label : 'Read aloud is unavailable in this browser'}>
      <button
        type="button"
        className="btn btn--icon formula-bar__action"
        aria-label={label}
        disabled={!supported || (disabled && !reading)}
        onMouseDown={(event) => event.preventDefault()}
        onClick={readCell}
      >
        <svg
          aria-hidden="true"
          width="16"
          height="16"
          viewBox="0 0 24 24"
          fill="none"
          stroke="currentColor"
          strokeWidth="2"
          strokeLinecap="round"
          strokeLinejoin="round"
        >
          {reading ? (
            <rect x="6" y="6" width="12" height="12" rx="1" />
          ) : (
            <>
              <path d="M11 5 6 9H3v6h3l5 4z" />
              <path d="M15 9a4 4 0 0 1 0 6m3-9a8 8 0 0 1 0 12" />
            </>
          )}
        </svg>
      </button>
    </Tooltip>
  );
}
