import { useEffect, useEffectEvent, useState } from "react";
import { hasOpenDialog } from "../shell/Dialog.tsx";

/** Deixa abrir um arquivo soltando-o sobre a janela. Diz se há um passando por cima. */
export function useFileDrop(onDrop: (file: File) => void): boolean {
  const [isOver, setIsOver] = useState(false);
  const drop = useEffectEvent(onDrop);

  useEffect(() => {
    // Textos arrastados de um campo para outro seguem o caminho normal.
    const hasFile = (event: DragEvent) => event.dataTransfer?.types.includes("Files") ?? false;
    const over = (event: DragEvent) => {
      if (!hasFile(event)) return;
      event.preventDefault();
      const accepts = !hasOpenDialog();
      event.dataTransfer!.dropEffect = accepts ? "copy" : "none";
      setIsOver(accepts);
    };
    const leave = (event: DragEvent) => {
      // Passar de um elemento para outro também avisa. Só interessa quando sai da janela.
      if (event.relatedTarget === null) setIsOver(false);
    };
    const release = (event: DragEvent) => {
      if (!hasFile(event)) return;
      event.preventDefault();
      setIsOver(false);
      const file = event.dataTransfer!.files[0];
      if (file && !hasOpenDialog()) drop(file);
    };
    window.addEventListener("dragover", over);
    window.addEventListener("dragleave", leave);
    window.addEventListener("drop", release);
    return () => {
      window.removeEventListener("dragover", over);
      window.removeEventListener("dragleave", leave);
      window.removeEventListener("drop", release);
    };
  }, []);

  return isOver;
}
