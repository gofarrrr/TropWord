import { useCallback, useState } from 'react';

/** Visibility flags of the app-level modals with stable open/close callbacks. (The compare modal lives in useCompareFlow.) */
export function useModalFlags() {
  const [showExportModal, setShowExportModal] = useState(false);
  const [showMcpModal, setShowMcpModal] = useState(false);
  const [showDocPicker, setShowDocPicker] = useState(false);
  const [showNewDocModal, setShowNewDocModal] = useState(false);
  const [showCommandPalette, setShowCommandPalette] = useState(false);

  const openExportModal = useCallback(() => setShowExportModal(true), []);
  const closeExportModal = useCallback(() => setShowExportModal(false), []);
  const openMcpModal = useCallback(() => setShowMcpModal(true), []);
  const closeMcpModal = useCallback(() => setShowMcpModal(false), []);
  const openDocPicker = useCallback(() => setShowDocPicker(true), []);
  const closeDocPicker = useCallback(() => setShowDocPicker(false), []);
  const openNewDocModal = useCallback(() => setShowNewDocModal(true), []);
  const closeNewDocModal = useCallback(() => setShowNewDocModal(false), []);
  const openCommandPalette = useCallback(() => setShowCommandPalette(true), []);
  const closeCommandPalette = useCallback(() => setShowCommandPalette(false), []);

  return {
    setShowExportModal, setShowMcpModal, setShowDocPicker, setShowNewDocModal, setShowCommandPalette,
    showExportModal, openExportModal, closeExportModal,
    showMcpModal, openMcpModal, closeMcpModal,
    showDocPicker, openDocPicker, closeDocPicker,
    showNewDocModal, openNewDocModal, closeNewDocModal,
    showCommandPalette, openCommandPalette, closeCommandPalette,
  };
}
