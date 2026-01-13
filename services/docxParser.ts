
import JSZip from 'jszip';
import { TrackedChange, EditType } from '../types';

/**
 * Extracts tracked changes from a .docx file or binary data.
 */
export const parseTrackedChanges = async (input: File | ArrayBuffer | Uint8Array): Promise<TrackedChange[]> => {
  const zip = new JSZip();
  const content = await zip.loadAsync(input);
  const documentXml = await content.file('word/document.xml')?.async('string');

  if (!documentXml) {
    throw new Error('Could not find word/document.xml in the .docx package.');
  }

  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(documentXml, 'text/xml');
  
  const changes: TrackedChange[] = [];
  let currentParagraphIndex = 0;

  const body = xmlDoc.getElementsByTagName('w:body')[0];
  if (!body) return [];

  const paragraphs = Array.from(body.getElementsByTagName('w:p'));
  
  paragraphs.forEach((pNode) => {
    currentParagraphIndex++;
    
    const ins = Array.from(pNode.getElementsByTagName('w:ins'));
    const dels = Array.from(pNode.getElementsByTagName('w:del'));
    const edits = [...ins, ...dels];

    edits.forEach((edit) => {
      const type = edit.nodeName === 'w:ins' ? EditType.INSERTION : EditType.DELETION;
      const author = edit.getAttribute('w:author') || 'Unknown';
      const date = edit.getAttribute('w:date') || '';
      
      let text = '';
      const tNodes = Array.from(edit.getElementsByTagName('w:t'));
      const delTNodes = Array.from(edit.getElementsByTagName('w:delText'));
      
      [...tNodes, ...delTNodes].forEach(t => {
        text += t.textContent || '';
      });

      if (text.trim()) {
        changes.push({
          id: `change-${changes.length}-${Math.random().toString(36).substr(2, 9)}`,
          type,
          author,
          date,
          text,
          paragraphIndex: currentParagraphIndex,
          lineNumber: currentParagraphIndex,
          context: pNode.textContent || ''
        });
      }
    });
  });

  return changes;
};
