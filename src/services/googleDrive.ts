export interface DriveFileItem {
  id: string;
  name: string;
  mimeType: string;
  size?: string;
  modifiedTime?: string;
  webViewLink?: string;
}

export interface DriveStorageQuota {
  limitBytes: number;
  usageBytes: number;
  usageInDriveBytes: number;
}

export type DriveFileFilter = 'all' | 'documents' | 'presentations';

const DRIVE_API_BASE = 'https://www.googleapis.com/drive/v3';
const DRIVE_UPLOAD_BASE = 'https://www.googleapis.com/upload/drive/v3';

export class DriveAuthError extends Error {
  constructor(message = 'Google Drive session expired. Please sign in again.') {
    super(message);
    this.name = 'DriveAuthError';
  }
}

async function handleDriveResponse(res: Response): Promise<Response> {
  if (res.status === 401) {
    throw new DriveAuthError();
  }
  if (!res.ok) {
    let detail = `Google Drive request failed (${res.status})`;
    try {
      const json = await res.json();
      if (json?.error?.message) {
        detail = json.error.message;
      }
    } catch {
      // Ignore JSON parse failure
    }
    throw new Error(detail);
  }
  return res;
}

function escapeDriveQuery(text: string): string {
  return text.replace(/\\/g, '\\\\').replace(/'/g, "\\'");
}

export async function listDriveFiles(params: {
  token: string;
  search?: string;
  filter?: DriveFileFilter;
  pageSize?: number;
}): Promise<DriveFileItem[]> {
  const clauses: string[] = ['trashed = false'];

  if (params.filter === 'documents') {
    clauses.push(
      "(mimeType = 'application/pdf' or mimeType = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' or mimeType = 'application/vnd.google-apps.document' or mimeType = 'text/plain')",
    );
  } else if (params.filter === 'presentations') {
    clauses.push(
      "(mimeType = 'application/vnd.openxmlformats-officedocument.presentationml.presentation' or mimeType = 'application/vnd.google-apps.presentation')",
    );
  } else {
    clauses.push("mimeType != 'application/vnd.google-apps.folder'");
  }

  if (params.search && params.search.trim().length > 0) {
    clauses.push(`name contains '${escapeDriveQuery(params.search.trim())}'`);
  }

  const query = new URLSearchParams({
    q: clauses.join(' and '),
    pageSize: String(params.pageSize ?? 30),
    orderBy: 'modifiedTime desc',
    fields: 'files(id,name,mimeType,size,modifiedTime,webViewLink)',
  });

  const res = await fetch(`${DRIVE_API_BASE}/files?${query.toString()}`, {
    headers: { Authorization: `Bearer ${params.token}` },
  });
  await handleDriveResponse(res);
  const data = (await res.json()) as { files?: DriveFileItem[] };
  return data.files ?? [];
}

export async function findDriveFileByName(params: {
  token: string;
  name: string;
}): Promise<DriveFileItem | null> {
  const query = new URLSearchParams({
    q: `name = '${escapeDriveQuery(params.name)}' and trashed = false`,
    pageSize: '1',
    fields: 'files(id,name,mimeType,size,modifiedTime,webViewLink)',
  });
  const res = await fetch(`${DRIVE_API_BASE}/files?${query.toString()}`, {
    headers: { Authorization: `Bearer ${params.token}` },
  });
  await handleDriveResponse(res);
  const data = (await res.json()) as { files?: DriveFileItem[] };
  return data.files?.[0] ?? null;
}

export async function downloadDriveFileAsFile(params: {
  token: string;
  file: DriveFileItem;
}): Promise<File> {
  const { token, file } = params;
  let url = `${DRIVE_API_BASE}/files/${encodeURIComponent(file.id)}?alt=media`;
  let targetName = file.name;
  let targetMime = file.mimeType;

  if (file.mimeType === 'application/vnd.google-apps.document') {
    targetMime =
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    url = `${DRIVE_API_BASE}/files/${encodeURIComponent(file.id)}/export?mimeType=${encodeURIComponent(targetMime)}`;
    if (!targetName.toLowerCase().endsWith('.docx')) {
      targetName = `${targetName}.docx`;
    }
  } else if (file.mimeType === 'application/vnd.google-apps.presentation') {
    targetMime =
      'application/vnd.openxmlformats-officedocument.presentationml.presentation';
    url = `${DRIVE_API_BASE}/files/${encodeURIComponent(file.id)}/export?mimeType=${encodeURIComponent(targetMime)}`;
    if (!targetName.toLowerCase().endsWith('.pptx')) {
      targetName = `${targetName}.pptx`;
    }
  } else if (file.mimeType.startsWith('application/vnd.google-apps.')) {
    targetMime = 'text/plain';
    url = `${DRIVE_API_BASE}/files/${encodeURIComponent(file.id)}/export?mimeType=text/plain`;
    if (!targetName.toLowerCase().endsWith('.txt')) {
      targetName = `${targetName}.txt`;
    }
  }

  const res = await fetch(url, {
    headers: { Authorization: `Bearer ${token}` },
  });
  await handleDriveResponse(res);
  const blob = await res.blob();
  return new File([blob], targetName, { type: targetMime || blob.type });
}

export async function uploadBlobToDrive(params: {
  token: string;
  blob: Blob;
  fileName: string;
  mimeType: string;
  existingFileId?: string;
}): Promise<DriveFileItem> {
  const metadata = {
    name: params.fileName,
    mimeType: params.mimeType,
  };

  const form = new FormData();
  form.append(
    'metadata',
    new Blob([JSON.stringify(metadata)], { type: 'application/json' }),
  );
  form.append('file', params.blob, params.fileName);

  const isUpdate = Boolean(params.existingFileId);
  const endpoint = isUpdate
    ? `${DRIVE_UPLOAD_BASE}/files/${encodeURIComponent(params.existingFileId!)}?uploadType=multipart&fields=id,name,mimeType,size,modifiedTime,webViewLink`
    : `${DRIVE_UPLOAD_BASE}/files?uploadType=multipart&fields=id,name,mimeType,size,modifiedTime,webViewLink`;

  const res = await fetch(endpoint, {
    method: isUpdate ? 'PATCH' : 'POST',
    headers: { Authorization: `Bearer ${params.token}` },
    body: form,
  });
  await handleDriveResponse(res);
  return (await res.json()) as DriveFileItem;
}

export async function deleteDriveFile(params: {
  token: string;
  fileId: string;
}): Promise<void> {
  const res = await fetch(
    `${DRIVE_API_BASE}/files/${encodeURIComponent(params.fileId)}`,
    {
      method: 'DELETE',
      headers: { Authorization: `Bearer ${params.token}` },
    },
  );
  await handleDriveResponse(res);
}

export async function getDriveStorageQuota(
  token: string,
): Promise<DriveStorageQuota | null> {
  const res = await fetch(
    `${DRIVE_API_BASE}/about?fields=storageQuota`,
    {
      headers: { Authorization: `Bearer ${token}` },
    },
  );
  await handleDriveResponse(res);
  const data = (await res.json()) as {
    storageQuota?: {
      limit?: string;
      usage?: string;
      usageInDrive?: string;
    };
  };
  if (!data.storageQuota) return null;
  return {
    limitBytes: Number(data.storageQuota.limit ?? 0),
    usageBytes: Number(data.storageQuota.usage ?? 0),
    usageInDriveBytes: Number(data.storageQuota.usageInDrive ?? 0),
  };
}

export function formatDriveFileSize(sizeStr?: string): string {
  if (!sizeStr) return 'Google Doc';
  const bytes = Number(sizeStr);
  if (Number.isNaN(bytes) || bytes <= 0) return '—';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

export function formatDriveMimeLabel(mimeType: string): string {
  if (mimeType === 'application/pdf') return 'PDF';
  if (
    mimeType ===
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  ) {
    return 'DOCX';
  }
  if (
    mimeType ===
    'application/vnd.openxmlformats-officedocument.presentationml.presentation'
  ) {
    return 'PPTX';
  }
  if (mimeType === 'application/vnd.google-apps.document') return 'Google Doc';
  if (mimeType === 'application/vnd.google-apps.presentation')
    return 'Google Slides';
  if (mimeType === 'text/plain') return 'TXT';
  return 'File';
}
