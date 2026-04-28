import * as React from 'react';
import { useState, useEffect, useRef } from 'react';
import { IDrawingreviewProps } from './IDrawingreviewProps';
import { sp } from "@pnp/sp/presets/all";
import { getComments, getIssueTypes, getSiteUsers, getUploadedFiles, IComment, IIssueTypeOption, IUploadedFile, IUserOption } from '../services/spService';
import { tailwindStyles } from './tailwindStyles';

type Language = 'mn' | 'en';
type ViewMode = 'review' | 'library' | 'dashboard';
type AssigneeSummaryItem = {
  name: string;
  count: number;
};
type IssueTypeSummaryItem = {
  name: string;
  count: number;
};

const text = {
  mn: {
    title: 'Зургийн хяналт',
    heading: 'Зураг дээр тэмдэглэл, issue хөтлөх хэсэг',
    subheading: 'Зураг эсвэл PDF upload хийгээд, хүссэн цэг дээрээ дарж SharePoint руу тайлбар хадгална.',
    upload: 'Файл оруулах',
    reviewer: 'Шалгагч',
    totalIssues: 'Нийт issue',
    openIssues: 'Нээлттэй issue',
    noDrawing: 'Файл сонгогдоогүй байна',
    noDrawingDesc: 'Эхлээд зураг эсвэл PDF оруулна. Дараа нь зураг дээр дарж pin байрлуулаад тайлбар хадгалж болно.',
    newComment: 'Шинэ тайлбар',
    commentPlaceholder: 'Тайлбар бичнэ үү',
    cancel: 'Болих',
    save: 'Хадгалах',
    issuePanel: 'Issue хэсэг',
    comments: 'Тайлбарууд',
    noIssues: 'Одоогоор issue алга. Файл оруулаад canvas дээр дарж review эхлүүлнэ үү.',
    drawingPreview: 'Зургийн харагдац',
    language: 'Хэл',
    open: 'Нээлттэй',
    resolved: 'Шийдсэн',
    siteWarning: 'Энэ Teams tab буруу SharePoint site дээр нээгдсэн байна.',
    siteWarningDesc: 'Одоогийн site дээр DrawingComments, IssueType list болон Shared Documents сан алга. App-аа review list-үүд байгаа SharePoint site дээр tab байдлаар нэмнэ үү.'
  },
  en: {
    title: 'Drawing Review',
    heading: 'Markup and issue tracking for drawings',
    subheading: 'Upload an image or PDF, click anywhere on the file, and save review comments directly to SharePoint.',
    upload: 'Upload drawing',
    reviewer: 'Reviewer',
    totalIssues: 'Total Issues',
    openIssues: 'Open Issues',
    noDrawing: 'No drawing selected',
    noDrawingDesc: 'Start by uploading an image or PDF. After that you can click on the drawing to place a review pin and save a comment.',
    newComment: 'New comment',
    commentPlaceholder: 'Write comment',
    cancel: 'Cancel',
    save: 'Save',
    issuePanel: 'Issue Panel',
    comments: 'Comments',
    noIssues: 'No issues yet. Upload a file and click on the canvas to start reviewing.',
    drawingPreview: 'Drawing preview',
    language: 'Language',
    open: 'Open',
    resolved: 'Resolved',
    siteWarning: 'This Teams tab is opening on the wrong SharePoint site.',
    siteWarningDesc: 'The current site does not contain the DrawingComments list, IssueType list, or Shared Documents library. Add this app as a tab on the SharePoint site that hosts the review data.'
  }
};

const extraText = {
  mn: {
    reviewPage: 'Review',
    filesPage: 'Файлууд',
    previousFiles: 'Өмнөх оруулсан файлууд',
    previousFilesDesc: 'Өмнө нь SharePoint руу upload хийсэн зураг, PDF-ээс сонгож review үргэлжлүүлж болно.',
    openFile: 'Нээх',
    fileName: 'Файлын нэр',
    modifiedAt: 'Өөрчлөгдсөн',
    fileSize: 'Хэмжээ',
    noFiles: 'Өмнө upload хийсэн файл одоогоор алга.',
    currentFile: 'Нээсэн файл'
    ,
    fileLabel: 'Файлын нэр',
    filePlaceholder: 'Жишээ: Elevation-A',
    assignee: 'Хариуцагч',
    selectUser: 'Хэрэглэгч сонгох',
    noUserSelected: 'Сонгогдоогүй'
  },
  en: {
    reviewPage: 'Review',
    filesPage: 'Files',
    previousFiles: 'Previously Uploaded Files',
    previousFilesDesc: 'Choose a drawing or PDF that was uploaded earlier to continue reviewing it.',
    openFile: 'Open',
    fileName: 'File Name',
    modifiedAt: 'Modified',
    fileSize: 'Size',
    noFiles: 'No uploaded files found yet.',
    currentFile: 'Current File',
    fileLabel: 'File Name',
    filePlaceholder: 'Example: Elevation-A',
    assignee: 'Assignee',
    selectUser: 'Select user',
    noUserSelected: 'Unassigned'
  }
};

const dashboardText = {
  mn: {
    dashboardPage: 'Dashboard',
    dashboardTitle: 'Нийт issue dashboard',
    dashboardDesc: 'Бүх upload хийсэн файл дээрх issue-ийн товч хураангуй.',
    totalFiles: 'Нийт файл',
    resolvedIssues: 'Шийдсэн issue',
    recentIssues: 'Сүүлийн issue-үүд',
    issuesByFile: 'Файлын issue тоо',
    issuesByAssignee: 'Хариуцагчаар нь',
    issuesByType: 'Төрлөөр нь',
    topAssignees: 'Их issue-тэй хариуцагчид',
    noAssignees: 'Хариуцагчтай issue одоогоор алга.',
    noIssueTypes: 'Issue type бүртгэгдээгүй байна.',
    noRecentIssues: 'Issue одоогоор бүртгэгдээгүй.',
    allIssuesPanel: 'Нийт issue'
  },
  en: {
    dashboardPage: 'Dashboard',
    dashboardTitle: 'Issue Dashboard',
    dashboardDesc: 'A summary view of issues across all uploaded files.',
    totalFiles: 'Total Files',
    resolvedIssues: 'Resolved Issues',
    recentIssues: 'Recent Issues',
    issuesByFile: 'Issues By File',
    issuesByAssignee: 'By Assignee',
    issuesByType: 'By Type',
    topAssignees: 'Top Assignees',
    noAssignees: 'No assigned issues yet.',
    noIssueTypes: 'No issue types have been selected yet.',
    noRecentIssues: 'No issues have been created yet.',
    allIssuesPanel: 'All Issues'
  }
};

const resolveText = {
  mn: {
    closeIssue: 'Issue хаах',
    resolutionComment: 'Хаах тайлбар',
    resolutionPlaceholder: 'Issue хаагдсан шалтгаанаа бичнэ үү',
    saveClose: 'Хааж хадгалах',
    resolvedBy: 'Шийдсэн',
    myIssuesOnly: 'Өөрийн issue'
  },
  en: {
    closeIssue: 'Close issue',
    resolutionComment: 'Resolution comment',
    resolutionPlaceholder: 'Add a note about how this issue was resolved',
    saveClose: 'Save and close',
    resolvedBy: 'Resolved by',
    myIssuesOnly: 'My issues'
  }
};

const issueTypeText = {
  mn: {
    issueType: 'Issue type',
    selectIssueType: 'Issue type сонгох',
    untyped: 'Төрөл сонгоогүй'
  },
  en: {
    issueType: 'Issue type',
    selectIssueType: 'Select issue type',
    untyped: 'Untyped'
  }
};

const pinText = {
  mn: {
    addPin: 'Pin нэмэх',
    cancelPin: 'Pin болих'
  },
  en: {
    addPin: 'Add pin',
    cancelPin: 'Cancel pin'
  }
};

const Drawingreview: React.FC<IDrawingreviewProps> = (props) => {
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  const [language, setLanguage] = useState<Language>('mn');
  const [viewMode, setViewMode] = useState<ViewMode>('review');
  const [fileUrl, setFileUrl] = useState<string | null>(null);
  const [fileUrlSP, setFileUrlSP] = useState<string | null>(null);
  const [fileType, setFileType] = useState<'image' | 'pdf' | null>(null);
  const [fileNameInput, setFileNameInput] = useState<string>('');
  const [pinMode, setPinMode] = useState<boolean>(false);

  const [tempPin, setTempPin] = useState<{ x: number; y: number } | null>(null);
  const [comment, setComment] = useState("");
  const [selectedUserId, setSelectedUserId] = useState<string>('');
  const [selectedIssueType, setSelectedIssueType] = useState<string>('');
  const [resolvingIssueId, setResolvingIssueId] = useState<number | null>(null);
  const [resolutionComment, setResolutionComment] = useState<string>('');

  // 🔥 SHAREPOINT COMMENTS STATE
  const [comments, setComments] = useState<IComment[]>([]);
  const [uploadedFiles, setUploadedFiles] = useState<IUploadedFile[]>([]);
  const [siteUsers, setSiteUsers] = useState<IUserOption[]>([]);
  const [issueTypes, setIssueTypes] = useState<IIssueTypeOption[]>([]);

  // 🔥 LOAD COMMENTS
  const loadComments = async (): Promise<void> => {
    const data = await getComments(props.context);
    setComments(data);
  };

  const loadUploadedFiles = async (): Promise<void> => {
    const data = await getUploadedFiles(props.context);
    const sortedFiles = [...data].sort((a, b) =>
      new Date(b.TimeLastModified).getTime() - new Date(a.TimeLastModified).getTime()
    );

    setUploadedFiles(sortedFiles);
  };

  const loadSiteUsers = async (): Promise<void> => {
    const data = await getSiteUsers(props.context);
    const sortedUsers = [...data].sort((a, b) => a.Title.localeCompare(b.Title));
    setSiteUsers(sortedUsers);
  };

  const loadIssueTypes = async (): Promise<void> => {
    const data = await getIssueTypes(props.context);
    const sortedTypes = [...data].sort((a, b) => a.Title.localeCompare(b.Title));
    setIssueTypes(sortedTypes);
  };

  const initializeData = async (): Promise<void> => {
    await Promise.all([loadComments(), loadUploadedFiles(), loadSiteUsers(), loadIssueTypes()]);
  };

  useEffect(() => {
    initializeData().catch((error: unknown) => {
      console.error('INITIALIZE DATA ERROR:', error);
    });
  }, []);

  const detectFileType = (fileNameOrUrl: string): 'image' | 'pdf' => {
    return fileNameOrUrl.toLowerCase().endsWith('.pdf') ? 'pdf' : 'image';
  };

  const buildUploadFileName = (file: File): string => {
    const customName = fileNameInput.trim();
    if (!customName) {
      return file.name;
    }

    const extensionIndex = file.name.lastIndexOf('.');
    const extension = extensionIndex >= 0 ? file.name.slice(extensionIndex) : '';
    return `${customName}${extension}`;
  };

  const getAbsoluteFileUrl = (serverRelativeUrl: string): string => {
    return `${window.location.origin}${serverRelativeUrl}`;
  };

  const selectExistingFile = (file: IUploadedFile): void => {
    setFileUrlSP(file.ServerRelativeUrl);
    setFileUrl(getAbsoluteFileUrl(file.ServerRelativeUrl));
    setFileType(detectFileType(file.Name));
    setTempPin(null);
    setComment("");
    setSelectedUserId('');
    setSelectedIssueType('');
    setPinMode(false);
    setViewMode('review');
  };

  const formatFileSize = (size: string): string => {
    const bytes = Number(size);

    if (!bytes) {
      return '0 KB';
    }

    if (bytes >= 1024 * 1024) {
      return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
    }

    return `${Math.max(1, Math.round(bytes / 1024))} KB`;
  };

  // 🔥 Upload to SharePoint
  const uploadToSharePoint = async (file: File, uploadName: string): Promise<string> => {
    const folder = "Shared Documents";

    const result = await sp.web
      .getFolderByServerRelativeUrl(folder)
      .files.add(uploadName, file, true);

    return result.data.ServerRelativeUrl;
  };

  // 📌 Upload
  const handleUpload = async (e: React.ChangeEvent<HTMLInputElement>): Promise<void> => {
    const files = e.target.files;
    if (!files || files.length === 0) {
      return;
    }

    const file = files[0];
    if (!file) return;

    try {
      const uploadName = buildUploadFileName(file);
      const spUrl = await uploadToSharePoint(file, uploadName);
      setFileUrlSP(spUrl);
      setTempPin(null);
      setComment("");
      setSelectedUserId('');
      setSelectedIssueType('');
      setPinMode(false);

      const localUrl = URL.createObjectURL(file);
      setFileUrl(localUrl);
      setViewMode('review');
      setFileNameInput('');

      if (file.type === 'application/pdf') {
        setFileType('pdf');
      } else {
        setFileType('image');
      }

      await Promise.all([loadComments(), loadUploadedFiles()]);

    } catch (err) {
      console.error("UPLOAD ERROR:", err);
    }
  };

  const handleOpenFilePicker = (): void => {
    if (!fileNameInput.trim()) {
      return;
    }

    fileInputRef.current?.click();
  };

  // 📌 Click → pin
  const handleClick = (e: React.MouseEvent<HTMLDivElement>): void => {
    const rect = e.currentTarget.getBoundingClientRect();
    const x = (e.clientX - rect.left) / rect.width;
    const y = (e.clientY - rect.top) / rect.height;

    setTempPin({ x, y });
    setPinMode(false);
  };

  // 📌 SAVE COMMENT (🔥 REAL SYNC)
  const saveComment = async (): Promise<void> => {
    if (!tempPin || !comment || !fileUrlSP) return;

    try {
      const selectedUser = siteUsers.find((user) => String(user.Id) === selectedUserId);
      const payload: Record<string, string | number> = {
        Title: comment,
        X: tempPin.x,
        Y: tempPin.y,
        Status: "Open",
        FileUrl: fileUrlSP
      };

      if (selectedIssueType) {
        payload.IssueType = selectedIssueType;
      }

      if (selectedUser) {
        payload.AssignedToName = selectedUser.Title;
        payload.AssignedToEmail = selectedUser.Email;
      }

      let addResult;
      try {
        addResult = await sp.web.lists.getByTitle("DrawingComments").items.add(payload);
      } catch (saveError) {
        if (selectedIssueType) {
          console.error("ISSUETYPE SAVE ERROR:", saveError);
          delete payload.IssueType;
          addResult = await sp.web.lists.getByTitle("DrawingComments").items.add(payload);
        } else {
          throw saveError;
        }
      }

      if (selectedUser) {
        try {
          await addResult.item.validateUpdateListItem([
            {
              FieldName: "AssignedTo",
              FieldValue: JSON.stringify([{ Key: selectedUser.LoginName }])
            }
          ]);
        } catch (assignError) {
          console.error("ASSIGN USER ERROR:", assignError);
        }
      }

      // 🔥 REFRESH FROM SHAREPOINT
      await loadComments();

    } catch (err) {
      console.error("SAVE ERROR:", err);
    }

    setTempPin(null);
    setComment("");
    setSelectedUserId('');
    setSelectedIssueType('');
    setPinMode(false);
  };

  const resolveIssue = async (issueId: number): Promise<void> => {
    const note = resolutionComment.trim();
    if (!note) {
      return;
    }

    const currentUserEmail = props.context.pageContext.user.email || '';
    const currentUserName = props.context.pageContext.user.displayName || '';

    try {
      const payload: Record<string, string> = {
        Status: 'Resolved',
        ResolutionComment: note,
        ResolvedByName: currentUserName,
        ResolvedByEmail: currentUserEmail
      };

      try {
        await sp.web.lists.getByTitle("DrawingComments").items.getById(issueId).update(payload);
      } catch (updateError) {
        await sp.web.lists.getByTitle("DrawingComments").items.getById(issueId).update({
          Status: 'Resolved'
        });
        console.error("RESOLUTION FIELD UPDATE ERROR:", updateError);
      }

      await loadComments();
    } catch (err) {
      console.error("RESOLVE ISSUE ERROR:", err);
      return;
    }

    setResolvingIssueId(null);
    setResolutionComment('');
  };

  const handleResolveIssueClick = (issueId: number): void => {
    resolveIssue(issueId).catch((error: unknown) => {
      console.error('RESOLVE ISSUE CLICK ERROR:', error);
    });
  };

  const visibleComments = fileUrlSP
    ? comments.filter((c) => c.FileUrl === fileUrlSP)
    : [];
  const openIssues = visibleComments.filter((c) => c.Status !== 'Resolved').length;
  const t = { ...text[language], ...extraText[language], ...dashboardText[language], ...resolveText[language], ...issueTypeText[language], ...pinText[language] };
  const currentWebUrl = props.context.pageContext.web.absoluteUrl || '';
  const isLikelyWrongTeamsSite = currentWebUrl.toLowerCase().indexOf('/sites/onedrive') >= 0;
  const hasReviewArtifacts = uploadedFiles.length > 0 || comments.length > 0 || issueTypes.length > 0;
  const shouldShowSiteWarning = isLikelyWrongTeamsSite && !hasReviewArtifacts;
  const currentFile = uploadedFiles.find((file) => file.ServerRelativeUrl === fileUrlSP) || null;
  const currentUserEmail = (props.context.pageContext.user.email || '').toLowerCase();
  const totalIssuesCount = comments.length;
  const resolvedIssuesCount = comments.filter((c) => c.Status === 'Resolved').length;
  const unresolvedIssuesCount = Math.max(0, totalIssuesCount - resolvedIssuesCount);
  const recentIssues = [...comments].sort((a, b) => b.Id - a.Id).slice(0, 6);
  const issuesByFile = uploadedFiles
    .map((file) => {
      const fileIssues = comments.filter((c) => c.FileUrl === file.ServerRelativeUrl);
      return {
        ...file,
        issueCount: fileIssues.length,
        openCount: fileIssues.filter((c) => c.Status !== 'Resolved').length
      };
    })
    .filter((file) => file.issueCount > 0)
    .sort((a, b) => b.issueCount - a.issueCount)
    .slice(0, 8);
  const assigneeSummaryMap = comments.reduce((acc, item: IComment) => {
    const key = item.AssignedToName || '';
    if (!key) {
      return acc;
    }

    if (!acc[key]) {
      acc[key] = { name: key, count: 0 };
    }

    acc[key].count += 1;
    return acc;
  }, {} as Record<string, AssigneeSummaryItem>);
  const assigneeSummary: AssigneeSummaryItem[] = Object.keys(assigneeSummaryMap)
    .map((key: string) => assigneeSummaryMap[key])
    .sort((a: AssigneeSummaryItem, b: AssigneeSummaryItem) => b.count - a.count)
    .slice(0, 5);
  const issueTypeSummaryMap = comments.reduce((acc, item: IComment) => {
    const key = item.IssueType || t.untyped;
    if (!acc[key]) {
      acc[key] = { name: key, count: 0 };
    }

    acc[key].count += 1;
    return acc;
  }, {} as Record<string, IssueTypeSummaryItem>);
  const issueTypeSummary: IssueTypeSummaryItem[] = Object.keys(issueTypeSummaryMap)
    .map((key: string) => issueTypeSummaryMap[key])
    .sort((a: IssueTypeSummaryItem, b: IssueTypeSummaryItem) => b.count - a.count)
    .slice(0, 6);
  const pieRadius = 58;
  const pieCircumference = 2 * Math.PI * pieRadius;
  const resolvedRatio = totalIssuesCount > 0 ? resolvedIssuesCount / totalIssuesCount : 0;
  const resolvedDashOffset = pieCircumference * (1 - resolvedRatio);
  const chartMaxIssueCount = issuesByFile.length > 0
    ? Math.max(...issuesByFile.map((file) => file.issueCount), 1)
    : 1;
  const assigneeChartMax = assigneeSummary.length > 0
    ? Math.max(...assigneeSummary.map((item) => item.count), 1)
    : 1;
  const issueTypeChartMax = issueTypeSummary.length > 0
    ? Math.max(...issueTypeSummary.map((item) => item.count), 1)
    : 1;
  const getFileNameFromUrl = (url?: string): string => {
    if (!url) {
      return '-';
    }

    const matchedFile = uploadedFiles.find((file) => file.ServerRelativeUrl === url);
    if (matchedFile) {
      return matchedFile.Name;
    }

    const segments = url.split('/');
    return segments[segments.length - 1] || url;
  };
  const getStatusLabel = (status: string): string => {
    if (status === 'Resolved') {
      return t.resolved;
    }

    if (status === 'Open') {
      return t.open;
    }

    return status;
  };
  const canResolveIssue = (issue: IComment): boolean => {
    return issue.Status !== 'Resolved' && !!issue.AssignedToEmail && issue.AssignedToEmail.toLowerCase() === currentUserEmail;
  };
  const commentPopupStyle = tempPin ? {
    left: `clamp(9.5rem, ${tempPin.x * 100}%, calc(100% - 9.5rem))`,
    ...(tempPin.y > 0.62
      ? { bottom: `calc(${(1 - tempPin.y) * 100}% + 0.75rem)` }
      : { top: `calc(${tempPin.y * 100}% + 0.75rem)` })
  } : undefined;

  return (
    <div className="drawingreview-shell min-h-screen bg-gradient-to-br from-slate-50 via-white to-blue-50 p-4 md:p-6">
      <style>{tailwindStyles}</style>
      <div className="mx-auto grid max-w-7xl gap-6 xl:grid-cols-[minmax(0,1fr)_340px]">
        <section className="overflow-hidden rounded-[28px] border border-slate-200/80 bg-white shadow-soft">
          <div className="border-b border-slate-200 bg-slate-900 px-6 py-5 text-white">
            <div className="flex flex-col gap-4 lg:flex-row lg:items-center lg:justify-between">
              <div>
                <p className="text-xs font-semibold uppercase tracking-[0.3em] text-blue-200">{t.title}</p>
                <h2 className="mt-2 text-2xl font-bold tracking-tight">{t.heading}</h2>
                <p className="mt-2 max-w-2xl text-sm text-slate-300">
                  {t.subheading}
                </p>
                <div className="mt-4 inline-flex rounded-2xl border border-white/10 bg-white/5 p-1 text-sm backdrop-blur">
                  <button
                    type="button"
                    className={`rounded-xl px-4 py-2 font-semibold transition ${viewMode === 'dashboard' ? 'bg-white text-slate-900' : 'text-white/80 hover:bg-white/10'}`}
                    onClick={() => setViewMode('dashboard')}
                  >
                    {t.dashboardPage}
                  </button>
                  <button
                    type="button"
                    className={`rounded-xl px-4 py-2 font-semibold transition ${viewMode === 'review' ? 'bg-white text-slate-900' : 'text-white/80 hover:bg-white/10'}`}
                    onClick={() => setViewMode('review')}
                  >
                    {t.reviewPage}
                  </button>
                  <button
                    type="button"
                    className={`rounded-xl px-4 py-2 font-semibold transition ${viewMode === 'library' ? 'bg-white text-slate-900' : 'text-white/80 hover:bg-white/10'}`}
                    onClick={() => setViewMode('library')}
                  >
                    {t.filesPage}
                  </button>
                </div>
              </div>

              <div className="flex flex-col items-stretch gap-3 sm:flex-row sm:items-center">
                <div className="inline-flex items-center rounded-2xl border border-white/10 bg-white/5 p-1 text-sm backdrop-blur">
                  <span className="px-3 text-xs font-semibold uppercase tracking-[0.2em] text-slate-300">{t.language}</span>
                  <button
                    type="button"
                    className={`rounded-xl px-3 py-2 font-semibold transition ${language === 'mn' ? 'bg-white text-slate-900' : 'text-white/80 hover:bg-white/10'}`}
                    onClick={() => setLanguage('mn')}
                  >
                    MN
                  </button>
                  <button
                    type="button"
                    className={`rounded-xl px-3 py-2 font-semibold transition ${language === 'en' ? 'bg-white text-slate-900' : 'text-white/80 hover:bg-white/10'}`}
                    onClick={() => setLanguage('en')}
                  >
                    EN
                  </button>
                </div>

                <div className="min-w-[240px] rounded-2xl border border-white/10 bg-white/5 px-3 py-2 backdrop-blur">
                  <div className="text-[10px] font-semibold uppercase tracking-[0.2em] text-slate-300">{t.fileLabel}</div>
                  <input
                    value={fileNameInput}
                    onChange={(e) => setFileNameInput(e.target.value)}
                    placeholder={t.filePlaceholder}
                    className="mt-1 w-full bg-transparent text-sm text-slate-900 outline-none placeholder:text-slate-400"
                  />
                </div>

                <input
                  ref={fileInputRef}
                  type="file"
                  accept="image/*,.pdf"
                  onChange={handleUpload}
                  className="hidden"
                />
                <button
                  type="button"
                  onClick={handleOpenFilePicker}
                  disabled={!fileNameInput.trim()}
                  className={`inline-flex items-center justify-center rounded-2xl px-4 py-3 text-sm font-semibold transition ${
                    fileNameInput.trim()
                      ? 'bg-white text-slate-900 hover:bg-blue-50'
                      : 'cursor-not-allowed bg-slate-200 text-slate-500'
                  }`}
                >
                  {t.upload}
                </button>
              </div>
            </div>

            <div className="mt-5 grid gap-3 sm:grid-cols-3">
              <div className="rounded-2xl border border-white/10 bg-white/5 px-4 py-3 backdrop-blur">
                <div className="text-xs uppercase tracking-[0.24em] text-slate-300">{t.reviewer}</div>
                <div className="mt-1 text-sm font-semibold">{props.userName}</div>
              </div>
              <div className="rounded-2xl border border-white/10 bg-white/5 px-4 py-3 backdrop-blur">
                <div className="text-xs uppercase tracking-[0.24em] text-slate-300">{t.totalIssues}</div>
                <div className="mt-1 text-sm font-semibold">{visibleComments.length}</div>
              </div>
              <div className="rounded-2xl border border-white/10 bg-white/5 px-4 py-3 backdrop-blur">
                <div className="text-xs uppercase tracking-[0.24em] text-slate-300">{t.openIssues}</div>
                <div className="mt-1 text-sm font-semibold">{openIssues}</div>
              </div>
            </div>
          </div>

          <div className="p-4 md:p-6">
            {shouldShowSiteWarning && (
              <div className="mb-5 rounded-[24px] border border-amber-200 bg-amber-50 p-5">
                <h3 className="text-xl font-semibold text-amber-900">{t.siteWarning}</h3>
                <p className="mt-2 text-sm leading-6 text-amber-800">{t.siteWarningDesc}</p>
                <div className="mt-3 text-xs font-semibold uppercase tracking-[0.18em] text-amber-700">
                  {currentWebUrl}
                </div>
              </div>
            )}

            {viewMode === 'dashboard' && (
              <div className="space-y-5">
                <div className="rounded-[24px] border border-slate-200 bg-slate-50 p-5">
                  <h3 className="text-xl font-semibold text-slate-900">{t.dashboardTitle}</h3>
                  <p className="mt-2 text-sm leading-6 text-slate-500">{t.dashboardDesc}</p>
                </div>

                <div className="grid gap-4 md:grid-cols-3">
                  <div className="rounded-[24px] border border-slate-200 bg-white p-5 shadow-soft">
                    <div className="text-xs font-semibold uppercase tracking-[0.24em] text-slate-400">{t.totalFiles}</div>
                    <div className="mt-3 text-3xl font-bold text-slate-900">{uploadedFiles.length}</div>
                  </div>
                  <div className="rounded-[24px] border border-slate-200 bg-white p-5 shadow-soft">
                    <div className="text-xs font-semibold uppercase tracking-[0.24em] text-slate-400">{t.totalIssues}</div>
                    <div className="mt-3 text-3xl font-bold text-slate-900">{totalIssuesCount}</div>
                  </div>
                  <div className="rounded-[24px] border border-slate-200 bg-white p-5 shadow-soft">
                    <div className="text-xs font-semibold uppercase tracking-[0.24em] text-slate-400">{t.resolvedIssues}</div>
                    <div className="mt-3 text-3xl font-bold text-slate-900">{resolvedIssuesCount}</div>
                  </div>
                </div>

                <div className="grid gap-5 xl:grid-cols-2">
                  <div className="rounded-[24px] border border-slate-200 bg-white p-5">
                    <div className="text-xs font-semibold uppercase tracking-[0.24em] text-slate-400">Issue Status</div>
                    <div className="mt-5" style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', justifyContent: 'space-between', gap: '20px' }}>
                      <div style={{ position: 'relative', width: '160px', height: '160px', flexShrink: 0 }}>
                        <svg viewBox="0 0 160 160" style={{ width: '160px', height: '160px', transform: 'rotate(-90deg)' }}>
                          <circle
                            cx="80"
                            cy="80"
                            r={pieRadius}
                            fill="none"
                            stroke="#e2e8f0"
                            strokeWidth="18"
                          />
                          <circle
                            cx="80"
                            cy="80"
                            r={pieRadius}
                            fill="none"
                            stroke="#10b981"
                            strokeWidth="18"
                            strokeLinecap="round"
                            strokeDasharray={pieCircumference}
                            strokeDashoffset={resolvedDashOffset}
                          />
                        </svg>
                        <div style={{ position: 'absolute', inset: 0, display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', textAlign: 'center' }}>
                          <div className="text-3xl font-bold text-slate-900">{resolvedIssuesCount}</div>
                          <div className="text-xs uppercase tracking-[0.2em] text-slate-400">{t.resolved}</div>
                        </div>
                      </div>

                      <div style={{ flex: '1 1 240px', display: 'flex', flexDirection: 'column', gap: '12px', minWidth: '220px' }}>
                        <div style={{ border: '1px solid #a7f3d0', background: '#ecfdf5', borderRadius: '16px', padding: '12px 16px' }}>
                          <div style={{ fontSize: '12px', textTransform: 'uppercase', letterSpacing: '0.18em', color: '#047857' }}>{t.resolvedIssues}</div>
                          <div style={{ marginTop: '4px', fontSize: '24px', fontWeight: 700, color: '#064e3b' }}>{resolvedIssuesCount}</div>
                        </div>
                        <div style={{ border: '1px solid #fecdd3', background: '#fff1f2', borderRadius: '16px', padding: '12px 16px' }}>
                          <div style={{ fontSize: '12px', textTransform: 'uppercase', letterSpacing: '0.18em', color: '#be123c' }}>{t.openIssues}</div>
                          <div style={{ marginTop: '4px', fontSize: '24px', fontWeight: 700, color: '#881337' }}>{unresolvedIssuesCount}</div>
                        </div>
                      </div>
                    </div>
                  </div>

                  <div className="rounded-[24px] border border-slate-200 bg-white p-5">
                    <div className="text-xs font-semibold uppercase tracking-[0.24em] text-slate-400">{t.issuesByFile}</div>
                    <div className="mt-5">
                      <div style={{ display: 'flex', alignItems: 'flex-end', gap: '12px', overflowX: 'auto', height: '224px', border: '1px solid #e2e8f0', background: '#f8fafc', borderRadius: '16px', padding: '16px' }}>
                        {issuesByFile.length === 0 && (
                          <div style={{ display: 'flex', width: '100%', height: '100%', alignItems: 'center', justifyContent: 'center', fontSize: '14px', color: '#64748b' }}>
                            {t.noRecentIssues}
                          </div>
                        )}
                        {issuesByFile.map((file) => {
                          const barHeight = `${Math.max(14, (file.issueCount / chartMaxIssueCount) * 100)}%`;
                          return (
                            <button
                              key={file.ServerRelativeUrl}
                              type="button"
                              style={{ display: 'flex', minWidth: '76px', flex: '1 0 76px', flexDirection: 'column', alignItems: 'center', justifyContent: 'flex-end', gap: '8px', background: 'transparent', border: 'none' }}
                              onClick={() => selectExistingFile(file)}
                            >
                              <div style={{ display: 'flex', width: '100%', height: '100%', alignItems: 'flex-end' }}>
                                <div
                                  style={{ width: '100%', height: barHeight, borderTopLeftRadius: '16px', borderTopRightRadius: '16px', background: 'linear-gradient(to top, #2563eb, #38bdf8)', transition: 'filter 0.15s ease' }}
                                />
                              </div>
                              <div className="text-center text-xs font-semibold text-slate-600">
                                {file.issueCount}
                              </div>
                              <div style={{ textAlign: 'center', fontSize: '11px', color: '#64748b', lineHeight: 1.2 }}>
                                {file.Name}
                              </div>
                            </button>
                          );
                        })}
                      </div>
                    </div>
                  </div>

                  <div className="rounded-[24px] border border-slate-200 bg-white p-5">
                    <div className="text-xs font-semibold uppercase tracking-[0.24em] text-slate-400">{t.issuesByFile}</div>
                    <div className="mt-4 space-y-3">
                      {issuesByFile.length === 0 && (
                        <div className="rounded-2xl border border-dashed border-slate-200 bg-slate-50 px-4 py-8 text-center text-sm text-slate-500">
                          {t.noRecentIssues}
                        </div>
                      )}
                      {issuesByFile.map((file) => (
                        <button
                          key={file.ServerRelativeUrl}
                          type="button"
                          className="flex w-full items-center justify-between rounded-2xl border border-slate-200 bg-slate-50 px-4 py-3 text-left transition hover:border-blue-200 hover:bg-blue-50/40"
                          onClick={() => selectExistingFile(file)}
                        >
                          <div>
                            <div className="text-sm font-semibold text-slate-900">{file.Name}</div>
                            <div className="mt-1 text-xs uppercase tracking-[0.18em] text-slate-400">
                              {t.openIssues}: {file.openCount}
                            </div>
                          </div>
                          <div className="rounded-full bg-slate-900 px-3 py-1 text-xs font-semibold text-white">
                            {file.issueCount}
                          </div>
                        </button>
                      ))}
                    </div>
                  </div>

                  <div className="rounded-[24px] border border-slate-200 bg-white p-5">
                    <div className="text-xs font-semibold uppercase tracking-[0.24em] text-slate-400">{t.issuesByAssignee}</div>
                    <div className="mt-4 space-y-3">
                      {assigneeSummary.length === 0 && (
                        <div className="rounded-2xl border border-dashed border-slate-200 bg-slate-50 px-4 py-8 text-center text-sm text-slate-500">
                          {t.noAssignees}
                        </div>
                      )}
                      {assigneeSummary.map((item) => (
                        <div key={item.name} className="rounded-2xl border border-slate-200 bg-slate-50 px-4 py-3">
                          <div className="flex items-center justify-between gap-3">
                            <div className="text-sm font-semibold text-slate-900">{item.name}</div>
                            <div className="rounded-full bg-blue-100 px-3 py-1 text-xs font-semibold text-blue-700">
                              {item.count}
                            </div>
                          </div>
                          <div style={{ marginTop: '10px', height: '8px', width: '100%', borderRadius: '9999px', background: '#dbeafe', overflow: 'hidden' }}>
                            <div
                              style={{
                                height: '100%',
                                width: `${Math.max(10, (item.count / assigneeChartMax) * 100)}%`,
                                borderRadius: '9999px',
                                background: 'linear-gradient(to right, #2563eb, #38bdf8)'
                              }}
                            />
                          </div>
                        </div>
                      ))}
                    </div>
                  </div>

                  <div className="rounded-[24px] border border-slate-200 bg-white p-5">
                    <div className="text-xs font-semibold uppercase tracking-[0.24em] text-slate-400">{t.issuesByType}</div>
                    <div className="mt-4 space-y-3">
                      {issueTypeSummary.length === 0 && (
                        <div className="rounded-2xl border border-dashed border-slate-200 bg-slate-50 px-4 py-8 text-center text-sm text-slate-500">
                          {t.noIssueTypes}
                        </div>
                      )}
                      {issueTypeSummary.map((item) => (
                        <div key={item.name} className="rounded-2xl border border-slate-200 bg-slate-50 px-4 py-3">
                          <div className="flex items-center justify-between gap-3">
                            <div className="text-sm font-semibold text-slate-900">{item.name}</div>
                            <div className="rounded-full bg-emerald-100 px-3 py-1 text-xs font-semibold text-emerald-700">
                              {item.count}
                            </div>
                          </div>
                          <div style={{ marginTop: '10px', height: '8px', width: '100%', borderRadius: '9999px', background: '#d1fae5', overflow: 'hidden' }}>
                            <div
                              style={{
                                height: '100%',
                                width: `${Math.max(10, (item.count / issueTypeChartMax) * 100)}%`,
                                borderRadius: '9999px',
                                background: 'linear-gradient(to right, #10b981, #34d399)'
                              }}
                            />
                          </div>
                        </div>
                      ))}
                    </div>
                  </div>
                </div>
              </div>
            )}

            {viewMode === 'library' && (
              <div className="space-y-4">
                <div className="rounded-[24px] border border-slate-200 bg-slate-50 p-5">
                  <h3 className="text-xl font-semibold text-slate-900">{t.previousFiles}</h3>
                  <p className="mt-2 text-sm leading-6 text-slate-500">{t.previousFilesDesc}</p>
                </div>

                {uploadedFiles.length === 0 && (
                  <div className="rounded-[24px] border border-dashed border-slate-200 bg-white px-6 py-10 text-center text-sm text-slate-500">
                    {t.noFiles}
                  </div>
                )}

                {uploadedFiles.length > 0 && (
                  <div className="grid gap-4">
                    {uploadedFiles.map((file) => (
                      <button
                        key={file.ServerRelativeUrl}
                        type="button"
                        className="flex flex-col gap-4 rounded-[24px] border border-slate-200 bg-white p-5 text-left transition hover:border-blue-200 hover:bg-blue-50/40"
                        onClick={() => selectExistingFile(file)}
                      >
                        <div className="flex items-start justify-between gap-4">
                          <div>
                            <div className="text-xs font-semibold uppercase tracking-[0.24em] text-slate-400">{t.fileName}</div>
                            <div className="mt-2 text-base font-semibold text-slate-900">{file.Name}</div>
                          </div>
                          <span className="rounded-full bg-blue-100 px-3 py-1 text-xs font-semibold text-blue-700">
                            {t.openFile}
                          </span>
                        </div>

                        <div className="grid gap-3 text-sm text-slate-500 sm:grid-cols-3">
                          <div>
                            <div className="text-xs uppercase tracking-[0.2em] text-slate-400">{t.modifiedAt}</div>
                            <div className="mt-1 font-medium text-slate-700">
                              {new Date(file.TimeLastModified).toLocaleString(language === 'mn' ? 'mn-MN' : 'en-US')}
                            </div>
                          </div>
                          <div>
                            <div className="text-xs uppercase tracking-[0.2em] text-slate-400">{t.fileSize}</div>
                            <div className="mt-1 font-medium text-slate-700">{formatFileSize(file.Length)}</div>
                          </div>
                          <div>
                            <div className="text-xs uppercase tracking-[0.2em] text-slate-400">{t.totalIssues}</div>
                            <div className="mt-1 font-medium text-slate-700">
                              {comments.filter((commentItem) => commentItem.FileUrl === file.ServerRelativeUrl).length}
                            </div>
                          </div>
                        </div>
                      </button>
                    ))}
                  </div>
                )}
              </div>
            )}

            {viewMode === 'review' && !fileUrl && (
              <div className="flex min-h-[480px] flex-col items-center justify-center rounded-[24px] border-2 border-dashed border-slate-200 bg-gradient-to-br from-slate-50 to-blue-50 px-6 text-center">
                <div className="rounded-full bg-white p-4 shadow-soft">
                  <span className="block text-3xl text-blue-600">+</span>
                </div>
                <h3 className="mt-5 text-xl font-semibold text-slate-900">{t.noDrawing}</h3>
                <p className="mt-2 max-w-md text-sm leading-6 text-slate-500">
                  {t.noDrawingDesc}
                </p>
              </div>
            )}

            {viewMode === 'review' && fileUrl && (
              <div className="space-y-3">
                <div className="flex justify-end">
                  <button
                    type="button"
                    className={`rounded-2xl px-4 py-2 text-sm font-semibold transition ${
                      pinMode
                        ? 'bg-rose-100 text-rose-700 hover:bg-rose-200'
                        : 'bg-blue-600 text-white hover:bg-blue-700'
                    }`}
                    onClick={() => {
                      setPinMode((prev) => !prev);
                      setTempPin(null);
                    }}
                  >
                    {pinMode ? t.cancelPin : t.addPin}
                  </button>
                </div>

                <div className="relative overflow-hidden rounded-[24px] border border-slate-200 bg-slate-100 shadow-inner">
                {fileType === 'image' && (
                  <img src={fileUrl} className="block max-h-[75vh] w-full object-contain" />
                )}

                {fileType === 'pdf' && (
                  <iframe
                    src={fileUrl}
                    className="block h-[75vh] w-full border-0 bg-white"
                    title={t.drawingPreview}
                  />
                )}

                {pinMode && (
                  <div
                    className="absolute inset-0 cursor-crosshair"
                    onClick={handleClick}
                  />
                )}

                {visibleComments.map((c) => (
                  <div
                    key={c.Id}
                    className={`absolute h-4 w-4 -translate-x-1/2 -translate-y-1/2 rounded-full border-2 border-white shadow-lg ${
                      c.Status === 'Resolved' ? 'bg-emerald-500' : 'bg-rose-500'
                    }`}
                    style={{
                      left: `${c.X * 100}%`,
                      top: `${c.Y * 100}%`
                    }}
                    title={c.Title}
                  />
                ))}

                {tempPin && (
                  <div
                    className="absolute z-10 w-72 -translate-x-1/2 rounded-2xl border border-slate-200 bg-white p-3 shadow-2xl"
                    style={commentPopupStyle}
                    onClick={(e) => e.stopPropagation()}
                  >
                    <div className="mb-2 text-sm font-semibold text-slate-900">{t.newComment}</div>
                    <input
                      value={comment}
                      onChange={(e) => setComment(e.target.value)}
                      placeholder={t.commentPlaceholder}
                      className="w-full rounded-xl border border-slate-300 px-3 py-2 text-sm outline-none transition focus:border-blue-500 focus:ring-4 focus:ring-blue-100"
                    />
                    <div className="mt-3">
                      <div className="mb-2 text-xs font-semibold uppercase tracking-[0.18em] text-slate-400">{t.issueType}</div>
                      <select
                        value={selectedIssueType}
                        onChange={(e) => setSelectedIssueType(e.target.value)}
                        className="w-full rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 outline-none transition focus:border-blue-500 focus:ring-4 focus:ring-blue-100"
                      >
                        <option value="">{t.selectIssueType}</option>
                        {issueTypes.map((issueType) => (
                          <option key={issueType.Id} value={issueType.Title}>
                            {issueType.Title}
                          </option>
                        ))}
                      </select>
                    </div>
                    <div className="mt-3">
                      <div className="mb-2 text-xs font-semibold uppercase tracking-[0.18em] text-slate-400">{t.assignee}</div>
                      <select
                        value={selectedUserId}
                        onChange={(e) => setSelectedUserId(e.target.value)}
                        className="w-full rounded-xl border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900 outline-none transition focus:border-blue-500 focus:ring-4 focus:ring-blue-100"
                      >
                        <option value="">{t.selectUser}</option>
                        {siteUsers.map((user) => (
                          <option key={user.Id} value={String(user.Id)}>
                            {user.Title} ({user.Email})
                          </option>
                        ))}
                      </select>
                    </div>
                    <div className="mt-3 flex justify-end gap-2">
                      <button
                        type="button"
                        className="rounded-xl px-3 py-2 text-sm font-medium text-slate-500 transition hover:bg-slate-100"
                        onClick={() => {
                          setTempPin(null);
                          setComment("");
                        }}
                      >
                        {t.cancel}
                      </button>
                      <button
                        type="button"
                        className="rounded-xl bg-blue-600 px-4 py-2 text-sm font-semibold text-white transition hover:bg-blue-700"
                        onClick={saveComment}
                      >
                        {t.save}
                      </button>
                    </div>
                  </div>
                )}
                </div>
              </div>
            )}
          </div>
        </section>

        <aside className="rounded-[28px] border border-slate-200/80 bg-white p-5 shadow-soft">
          <div className="flex items-center justify-between">
            <div>
              <p className="text-xs font-semibold uppercase tracking-[0.3em] text-slate-400">
                {viewMode === 'dashboard' ? t.allIssuesPanel : t.issuePanel}
              </p>
              <h3 className="mt-2 text-xl font-bold text-slate-900">
                {viewMode === 'dashboard' ? t.recentIssues : t.comments}
              </h3>
            </div>
            <div className="rounded-full bg-slate-100 px-3 py-1 text-sm font-semibold text-slate-700">
              {viewMode === 'dashboard' ? totalIssuesCount : visibleComments.length}
            </div>
          </div>

          {viewMode !== 'dashboard' && currentFile && (
            <div className="mt-5 rounded-2xl border border-slate-200 bg-slate-50 p-4">
              <div className="text-xs font-semibold uppercase tracking-[0.22em] text-slate-400">{t.currentFile}</div>
              <div className="mt-2 text-sm font-semibold text-slate-900">{currentFile.Name}</div>
            </div>
          )}

          <div className="mt-5 space-y-3">
            {viewMode === 'dashboard' && recentIssues.length === 0 && (
              <div className="rounded-2xl border border-dashed border-slate-200 bg-slate-50 px-4 py-8 text-center text-sm text-slate-500">
                {t.noRecentIssues}
              </div>
            )}

            {viewMode === 'dashboard' && recentIssues.map((c) => (
              <div key={c.Id} className="rounded-2xl border border-slate-200 bg-slate-50 p-4 transition hover:border-blue-200 hover:bg-blue-50/50">
                <div className="flex items-start justify-between gap-3">
                  <div>
                    <div className="text-sm font-semibold text-slate-900">{c.Title}</div>
                    <div className="mt-2 text-xs uppercase tracking-[0.18em] text-slate-400">{getFileNameFromUrl(c.FileUrl)}</div>
                  </div>
                  <span
                    className={`rounded-full px-2.5 py-1 text-xs font-semibold ${
                      c.Status === 'Resolved'
                        ? 'bg-emerald-100 text-emerald-700'
                        : 'bg-rose-100 text-rose-700'
                    }`}
                  >
                    {getStatusLabel(c.Status)}
                  </span>
                </div>
                <div className="mt-2 text-sm text-slate-500">
                  {t.assignee}: {c.AssignedToName || t.noUserSelected}
                </div>
                {c.IssueType && (
                  <div className="mt-2 text-sm text-slate-500">
                    {t.issueType}: {c.IssueType}
                  </div>
                )}
                {c.Status === 'Resolved' && (c.ResolutionComment || c.ResolvedByName) && (
                  <div className="mt-2 rounded-xl bg-emerald-50 px-3 py-2 text-sm text-emerald-800">
                    {c.ResolutionComment && <div>{c.ResolutionComment}</div>}
                    {c.ResolvedByName && (
                      <div className="mt-1 text-xs uppercase tracking-[0.16em] text-emerald-700">
                        {t.resolvedBy}: {c.ResolvedByName}
                      </div>
                    )}
                  </div>
                )}
                {canResolveIssue(c) && (
                  <div className="mt-3">
                    {resolvingIssueId !== c.Id && (
                      <button
                        type="button"
                        className="rounded-xl bg-emerald-600 px-3 py-2 text-sm font-semibold text-slate-900 transition hover:bg-emerald-700"
                        onClick={() => {
                          setResolvingIssueId(c.Id);
                          setResolutionComment('');
                        }}
                      >
                        {t.closeIssue}
                      </button>
                    )}
                    {resolvingIssueId === c.Id && (
                      <div className="space-y-2 rounded-xl border border-emerald-200 bg-emerald-50 p-3">
                        <div className="text-xs font-semibold uppercase tracking-[0.16em] text-emerald-700">{t.resolutionComment}</div>
                        <textarea
                          value={resolutionComment}
                          onChange={(e) => setResolutionComment(e.target.value)}
                          placeholder={t.resolutionPlaceholder}
                          className="min-h-[88px] w-full rounded-xl border border-emerald-200 bg-white px-3 py-2 text-sm text-slate-900 outline-none transition focus:border-emerald-500 focus:ring-4 focus:ring-emerald-100"
                        />
                        <div className="flex justify-end gap-2">
                          <button
                            type="button"
                            className="rounded-xl px-3 py-2 text-sm font-medium text-slate-500 transition hover:bg-white"
                            onClick={() => {
                              setResolvingIssueId(null);
                              setResolutionComment('');
                            }}
                          >
                            {t.cancel}
                          </button>
                          <button
                            type="button"
                            className="rounded-xl bg-emerald-600 px-3 py-2 text-sm font-semibold text-slate-900 transition hover:bg-emerald-700"
                            onClick={() => handleResolveIssueClick(c.Id)}
                          >
                            {t.saveClose}
                          </button>
                        </div>
                      </div>
                    )}
                  </div>
                )}
              </div>
            ))}

            {viewMode !== 'dashboard' && visibleComments.length === 0 && (
              <div className="rounded-2xl border border-dashed border-slate-200 bg-slate-50 px-4 py-8 text-center text-sm text-slate-500">
                {t.noIssues}
              </div>
            )}

            {viewMode !== 'dashboard' && visibleComments.map((c) => (
              <div key={c.Id} className="rounded-2xl border border-slate-200 bg-slate-50 p-4 transition hover:border-blue-200 hover:bg-blue-50/50">
                <div className="flex items-start justify-between gap-3">
                  <div className="text-sm font-semibold text-slate-900">{c.Title}</div>
                  <span
                    className={`rounded-full px-2.5 py-1 text-xs font-semibold ${
                      c.Status === 'Resolved'
                        ? 'bg-emerald-100 text-emerald-700'
                        : 'bg-rose-100 text-rose-700'
                    }`}
                  >
                    {getStatusLabel(c.Status)}
                  </span>
                </div>
                <div className="mt-3 text-xs uppercase tracking-[0.22em] text-slate-400">
                  X: {c.X.toFixed(3)} | Y: {c.Y.toFixed(3)}
                </div>
                <div className="mt-2 text-sm text-slate-500">
                  {t.assignee}: {c.AssignedToName || t.noUserSelected}
                </div>
                {c.IssueType && (
                  <div className="mt-2 text-sm text-slate-500">
                    {t.issueType}: {c.IssueType}
                  </div>
                )}
                {c.Status === 'Resolved' && (c.ResolutionComment || c.ResolvedByName) && (
                  <div className="mt-2 rounded-xl bg-emerald-50 px-3 py-2 text-sm text-emerald-800">
                    {c.ResolutionComment && <div>{c.ResolutionComment}</div>}
                    {c.ResolvedByName && (
                      <div className="mt-1 text-xs uppercase tracking-[0.16em] text-emerald-700">
                        {t.resolvedBy}: {c.ResolvedByName}
                      </div>
                    )}
                  </div>
                )}
                {canResolveIssue(c) && (
                  <div className="mt-3">
                    {resolvingIssueId !== c.Id && (
                      <button
                        type="button"
                        className="rounded-xl bg-emerald-600 px-3 py-2 text-sm font-semibold text-slate-900 transition hover:bg-emerald-700"
                        onClick={() => {
                          setResolvingIssueId(c.Id);
                          setResolutionComment('');
                        }}
                      >
                        {t.closeIssue}
                      </button>
                    )}
                    {resolvingIssueId === c.Id && (
                      <div className="space-y-2 rounded-xl border border-emerald-200 bg-emerald-50 p-3">
                        <div className="text-xs font-semibold uppercase tracking-[0.16em] text-emerald-700">{t.resolutionComment}</div>
                        <textarea
                          value={resolutionComment}
                          onChange={(e) => setResolutionComment(e.target.value)}
                          placeholder={t.resolutionPlaceholder}
                          className="min-h-[88px] w-full rounded-xl border border-emerald-200 bg-white px-3 py-2 text-sm text-slate-900 outline-none transition focus:border-emerald-500 focus:ring-4 focus:ring-emerald-100"
                        />
                        <div className="flex justify-end gap-2">
                          <button
                            type="button"
                            className="rounded-xl px-3 py-2 text-sm font-medium text-slate-500 transition hover:bg-white"
                            onClick={() => {
                              setResolvingIssueId(null);
                              setResolutionComment('');
                            }}
                          >
                            {t.cancel}
                          </button>
                          <button
                            type="button"
                            className="rounded-xl bg-emerald-600 px-3 py-2 text-sm font-semibold text-slate-900 transition hover:bg-emerald-700"
                            onClick={() => handleResolveIssueClick(c.Id)}
                          >
                            {t.saveClose}
                          </button>
                        </div>
                      </div>
                    )}
                  </div>
                )}
              </div>
            ))}
          </div>
        </aside>
      </div>
    </div>
  );
};

export default Drawingreview;
