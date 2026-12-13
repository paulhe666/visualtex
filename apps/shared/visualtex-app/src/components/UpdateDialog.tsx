import { useEffect, useMemo, useRef } from "react";
import {
  CheckCircle2,
  Download,
  Github,
  Globe,
  LoaderCircle,
  RefreshCw,
  Sparkles,
  Star,
  UserRound,
  UsersRound,
  WifiOff,
  Wrench,
  X,
} from "lucide-react";
import type { Language } from "../stores/editorStore";
import type { NativeUpdateStatus } from "../update/nativeUpdate";
import { localizeReleaseNotes } from "../update/releaseNotes";
import type { UpdateCheckResult } from "../update/updateService";
import wechatPayImageUrl from "../../../../../docs/images/wechat-pay.jpg";
import alipayImageUrl from "../../../../../docs/images/alipay.jpg";
import {
  VISUALTEX_QQ_GROUP_NUMBER,
  VISUALTEX_QQ_GROUP_QR_DATA_URL,
} from "../assets/visualtexQqGroup";

const QQ_GROUP_NUMBER = VISUALTEX_QQ_GROUP_NUMBER;
const QQ_GROUP_IMAGE_URL = VISUALTEX_QQ_GROUP_QR_DATA_URL;

/** In-app installation (desktop apps): the dialog downloads and installs instead of opening the release page. */
export interface UpdateDialogInstall {
  status: NativeUpdateStatus | null;
  /** Office programs to close before the installer runs */
  runningApps: string[];
  /** the last update did not finish */
  unfinished: boolean;
  onDownload: () => void;
  onCancel: () => void;
  onInstall: (force: boolean) => void;
}

const megabytes = (bytes: number) =>
  `${(bytes / 1048576).toFixed(bytes < 10 * 1048576 ? 1 : 0)} MB`;

interface Props {
  open: boolean;
  language: Language;
  checking: boolean;
  error: string;
  result: UpdateCheckResult | null;
  checkOnStartup: boolean;
  automaticPrompt: boolean;
  onCheckOnStartupChange: (enabled: boolean) => void;
  onRetry: () => void;
  /** the release's GitHub page (its installers) */
  onOpenRelease: () => void;
  /** the download section of VisualTeX's website */
  onOpenWebsite: () => void;
  onOpenProject: () => void;
  /** no automatic reminder of this version */
  onSkipVersion: () => void;
  onClose: () => void;
  install?: UpdateDialogInstall | null;
}

export function UpdateDialog({
  open,
  language,
  checking,
  error,
  result,
  checkOnStartup,
  automaticPrompt,
  onCheckOnStartupChange,
  onRetry,
  onOpenRelease,
  onOpenWebsite,
  onOpenProject,
  onSkipVersion,
  onClose,
  install = null,
}: Props) {
  const dialogRef = useRef<HTMLElement>(null);
  const previousFocusRef = useRef<HTMLElement | null>(null);
  const isEn = language === "en";
  const releaseNotes = useMemo(
    () => localizeReleaseNotes(result?.releaseNotes ?? "", language),
    [language, result?.releaseNotes],
  );

  useEffect(() => {
    if (!open) return;
    previousFocusRef.current = document.activeElement as HTMLElement | null;
    const frame = window.requestAnimationFrame(() => {
      dialogRef.current?.querySelector<HTMLElement>("button")?.focus();
    });
    const handleKeyDown = (event: KeyboardEvent) => {
      if (event.key === "Escape") {
        event.preventDefault();
        onClose();
        return;
      }
      if (event.key !== "Tab" || !dialogRef.current) return;
      const focusable = Array.from(
        dialogRef.current.querySelectorAll<HTMLElement>(
          'button:not(:disabled), input:not(:disabled), [tabindex]:not([tabindex="-1"])',
        ),
      );
      const first = focusable[0];
      const last = focusable[focusable.length - 1];
      if (!first || !last) return;
      if (event.shiftKey && document.activeElement === first) {
        event.preventDefault();
        last.focus();
      } else if (!event.shiftKey && document.activeElement === last) {
        event.preventDefault();
        first.focus();
      }
    };
    document.addEventListener("keydown", handleKeyDown);
    return () => {
      window.cancelAnimationFrame(frame);
      document.removeEventListener("keydown", handleKeyDown);
      previousFocusRef.current?.focus({ preventScroll: true });
    };
  }, [open, onClose]);

  if (!open) return null;

  const updateAvailable = Boolean(result?.updateAvailable);
  const installer = install && updateAvailable && result?.install?.canInstall ? install : null;
  const phase = installer?.status?.phase ?? "idle";
  const installerSize = result?.install?.size ?? 0;
  const downloaded = installer?.status?.downloaded ?? 0;
  const downloadTotal = installer?.status?.total || installerSize;
  const percent =
    downloadTotal > 0 ? Math.min(100, Math.floor((downloaded * 100) / downloadTotal)) : 0;
  const transferring = phase === "downloading" || phase === "verifying";
  const installError = phase === "failed" ? (installer?.status?.error ?? "") : "";
  const closeFirst = phase === "ready" ? (installer?.runningApps ?? []) : [];
  const showInstallPanel = Boolean(
    installer && (installer.unfinished || transferring || installError || closeFirst.length > 0),
  );
  const hasReleaseNotes =
    releaseNotes.features.length > 0 ||
    releaseNotes.fixes.length > 0 ||
    releaseNotes.other.length > 0;
  const publishedDate = result?.publishedAt
    ? new Intl.DateTimeFormat(isEn ? "en-US" : "zh-CN", {
        year: "numeric",
        month: "short",
        day: "numeric",
      }).format(new Date(result.publishedAt))
    : "";
  const title = checking
    ? isEn
      ? "Checking for updates"
      : "正在检查更新"
    : error
      ? isEn
        ? "Unable to check for updates"
        : "无法检查更新"
      : updateAvailable
        ? isEn
          ? "A new version is available"
          : "发现新版本"
        : isEn
          ? "VisualTeX is up to date"
          : "VisualTeX 已是最新版本";

  return (
    <div className="modal-backdrop update-backdrop" role="presentation">
      <section
        ref={dialogRef}
        className="update-dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby="update-dialog-title"
      >
        <header className="dialog-header update-dialog-header">
          <div className="update-title-group">
            <span
              className={
                "update-dialog-icon " +
                (error ? "is-error" : updateAvailable ? "is-available" : "")
              }
            >
              {checking ? (
                <LoaderCircle size={19} className="is-spinning" />
              ) : error ? (
                <WifiOff size={19} />
              ) : updateAvailable ? (
                <Download size={19} />
              ) : (
                <CheckCircle2 size={19} />
              )}
            </span>
            <div>
              <h2 id="update-dialog-title">{title}</h2>
            </div>
          </div>
          <button
            type="button"
            className="icon-button"
            onClick={onClose}
            aria-label={isEn ? "Close" : "关闭"}
          >
            <X size={18} />
          </button>
        </header>

        <div className="update-dialog-content">
          {checking ? null : error ? (
            <code>{error}</code>
          ) : result ? (
            <>
              <div className="update-version-row">
                <span>
                  <span>{isEn ? "Installed" : "当前版本"}</span>
                  <strong>v{result.currentVersion}</strong>
                </span>
                <RefreshCw size={16} aria-hidden="true" />
                <span>
                  <span>{isEn ? "Latest" : "最新版本"}</span>
                  <strong>v{result.latestVersion}</strong>
                </span>
              </div>

              {updateAvailable ? (
                <>
                  {showInstallPanel && installer && (
                    <div className="update-install-panel">
                      {installer.unfinished && (
                        <p className="update-install-note">
                          {isEn ? "The last update did not finish." : "上次更新没有完成。"}
                        </p>
                      )}
                      {transferring && (
                        <>
                          <div
                            className="update-progress"
                            role="progressbar"
                            aria-valuemin={0}
                            aria-valuemax={100}
                            aria-valuenow={phase === "verifying" ? 100 : percent}
                          >
                            <span style={{ width: `${phase === "verifying" ? 100 : percent}%` }} />
                          </div>
                          <span className="update-progress-text">
                            {phase === "verifying"
                              ? isEn
                                ? "Checking the installer"
                                : "正在校验安装包"
                              : `${percent}% · ${megabytes(downloaded)} / ${megabytes(downloadTotal)}`}
                          </span>
                        </>
                      )}
                      {installError && <code>{installError}</code>}
                      {closeFirst.length > 0 && (
                        <p className="update-install-note">
                          {isEn ? "Close first: " : "请先关闭："}
                          {closeFirst.join(isEn ? ", " : "、")}
                        </p>
                      )}
                    </div>
                  )}

                  <div className="update-release-heading">
                    <strong>{result.releaseName}</strong>
                    {publishedDate && (
                      <span>
                        {isEn ? `Published ${publishedDate}` : `发布于 ${publishedDate}`}
                      </span>
                    )}
                  </div>

                  <div className="update-download-links">
                    <button type="button" className="update-download-link" onClick={onOpenWebsite}>
                      <Globe size={14} aria-hidden="true" />
                      <span>{isEn ? "Website download" : "官网下载"}</span>
                    </button>
                    <button type="button" className="update-download-link" onClick={onOpenRelease}>
                      <Github size={14} aria-hidden="true" />
                      <span>{isEn ? "GitHub download" : "GitHub 下载"}</span>
                    </button>
                  </div>

                  {hasReleaseNotes ? (
                    <div className="update-release-notes">
                      {releaseNotes.features.length > 0 && (
                        <section>
                          <h3>
                            <Sparkles size={15} />
                            {isEn ? "New features" : "新增功能"}
                          </h3>
                          <ul>
                            {releaseNotes.features.map((item, index) => (
                              <li key={`feature-${index}`}>{item}</li>
                            ))}
                          </ul>
                        </section>
                      )}
                      {releaseNotes.fixes.length > 0 && (
                        <section>
                          <h3>
                            <Wrench size={15} />
                            {isEn ? "Bug fixes" : "问题修复"}
                          </h3>
                          <ul>
                            {releaseNotes.fixes.map((item, index) => (
                              <li key={`fix-${index}`}>{item}</li>
                            ))}
                          </ul>
                        </section>
                      )}
                      {releaseNotes.other.length > 0 && (
                        <section>
                          <h3>{isEn ? "Other changes" : "其他更新"}</h3>
                          <ul>
                            {releaseNotes.other.map((item, index) => (
                              <li key={`other-${index}`}>{item}</li>
                            ))}
                          </ul>
                        </section>
                      )}
                    </div>
                  ) : (
                    <p>
                      {isEn
                        ? "Release notes and installers: GitHub Releases."
                        : "更新说明与安装包：GitHub Releases。"}
                    </p>
                  )}

                </>
              ) : (
                <p>
                  {isEn
                    ? "Up to date."
                    : "已是最新版本。"}
                </p>
              )}

              <section className="update-project-card" aria-label={isEn ? "Project information" : "项目信息"}>
                <div className="update-project-author">
                  <UserRound size={15} aria-hidden="true" />
                  <span>
                    <small>{isEn ? "Author" : "作者"}</small>
                    <strong>paulhe666</strong>
                  </span>
                </div>
                <button
                  type="button"
                  className="update-project-link"
                  onClick={onOpenProject}
                  title="https://github.com/paulhe666/visualtex"
                >
                  <Github size={15} aria-hidden="true" />
                  <span>github.com/paulhe666/visualtex</span>
                </button>
                <p>
                  <Star size={14} aria-hidden="true" />
                  {isEn
                    ? "If you like the project, please give it a Star!"
                    : "如果觉得项目不错请点个 Star 噢！"}
                </p>
              </section>

              <section
                className="update-community-card"
                aria-label={isEn ? "VisualTeX support and community" : "VisualTeX 支持与交流"}
              >
                <div className="update-community-copy">
                  <span className="update-community-icon" aria-hidden="true">
                    <UsersRound size={18} />
                  </span>
                  <div>
                    <strong>{isEn ? "Support & community" : "支持与交流"}</strong>
                    <p className="update-community-disclaimer">
                      {isEn
                        ? "Tips via WeChat Pay and Alipay are voluntary and do not affect any feature. QQ group for discussion."
                        : "微信、支付宝打赏完全自愿，不影响任何功能；QQ 群用于交流。"}
                    </p>
                    <span className="update-community-number">
                      {isEn ? "QQ group: " : "QQ群号："}<b>{QQ_GROUP_NUMBER}</b>
                    </span>
                  </div>
                </div>
                <div className="update-community-qr-row">
                  <figure className="update-community-qr-card">
                    <figcaption>{isEn ? "WeChat tip" : "微信打赏"}</figcaption>
                    <img
                      src={wechatPayImageUrl}
                      alt={isEn ? "VisualTeX WeChat Pay QR code" : "VisualTeX 微信收款二维码"}
                      loading="eager"
                    />
                  </figure>
                  <figure className="update-community-qr-card">
                    <figcaption>{isEn ? "Alipay tip" : "支付宝打赏"}</figcaption>
                    <img
                      src={alipayImageUrl}
                      alt={isEn ? "VisualTeX Alipay QR code" : "VisualTeX 支付宝收款二维码"}
                      loading="eager"
                    />
                  </figure>
                  <figure className="update-community-qr-card">
                    <figcaption>{isEn ? "QQ group" : "QQ群"}</figcaption>
                    <img
                      src={QQ_GROUP_IMAGE_URL}
                      alt={`VisualTeX QQ ${isEn ? "group" : "群"} ${QQ_GROUP_NUMBER} QR code`}
                      loading="eager"
                    />
                  </figure>
                </div>
              </section>
            </>
          ) : null}

          <label className="update-preference-row">
            <input
              type="checkbox"
              checked={automaticPrompt ? !checkOnStartup : checkOnStartup}
              onChange={(event) =>
                onCheckOnStartupChange(
                  automaticPrompt ? !event.target.checked : event.target.checked,
                )
              }
            />
            <span>
              <strong>
                {automaticPrompt
                  ? isEn
                    ? "Do not remind me again"
                    : "以后不再提醒"
                  : isEn
                    ? "Check automatically on startup"
                    : "启动时自动检查更新"}
              </strong>
            </span>
          </label>
        </div>

        <footer className="dialog-footer update-dialog-footer">
          {updateAvailable && !checking && !error && !transferring && phase !== "installing" ? (
            <button type="button" className="secondary-button" onClick={onSkipVersion}>
              {isEn ? "Skip this version" : "跳过此版本"}
            </button>
          ) : null}
          <button type="button" className="secondary-button" onClick={onClose}>
            {isEn ? "Later" : "稍后"}
          </button>
          {checking ? (
            <button type="button" className="primary-button" disabled>
              <LoaderCircle size={15} className="is-spinning" />
              {isEn ? "Checking…" : "检查中…"}
            </button>
          ) : error ? (
            <button type="button" className="primary-button" onClick={onRetry}>
              <RefreshCw size={15} /> {isEn ? "Try again" : "重新检查"}
            </button>
          ) : installer ? (
            transferring ? (
              <>
                <button type="button" className="secondary-button" onClick={installer.onCancel}>
                  {isEn ? "Cancel download" : "取消下载"}
                </button>
                <button type="button" className="primary-button" disabled>
                  <LoaderCircle size={15} className="is-spinning" />
                  {phase === "verifying" ? (isEn ? "Checking…" : "校验中…") : `${percent}%`}
                </button>
              </>
            ) : closeFirst.length > 0 ? (
              <>
                <button
                  type="button"
                  className="secondary-button"
                  onClick={() => installer.onInstall(true)}
                >
                  {isEn ? "Install anyway" : "仍然安装"}
                </button>
                <button
                  type="button"
                  className="primary-button"
                  onClick={() => installer.onInstall(false)}
                >
                  <RefreshCw size={15} /> {isEn ? "Check again" : "重新检查"}
                </button>
              </>
            ) : phase === "ready" ? (
              <button
                type="button"
                className="primary-button"
                onClick={() => installer.onInstall(false)}
              >
                <Download size={15} /> {isEn ? "Install and restart" : "安装并重启"}
              </button>
            ) : phase === "installing" ? (
              <button type="button" className="primary-button" disabled>
                <LoaderCircle size={15} className="is-spinning" />
                {isEn ? "Installing…" : "正在安装…"}
              </button>
            ) : (
              <button type="button" className="primary-button" onClick={installer.onDownload}>
                <Download size={15} />{" "}
                {phase === "failed"
                  ? isEn
                    ? "Download again"
                    : "重新下载"
                  : isEn
                    ? `Download (${megabytes(installerSize)})`
                    : `下载更新（${megabytes(installerSize)}）`}
              </button>
            )
          ) : updateAvailable ? null : (
            <button type="button" className="primary-button" onClick={onClose}>
              {isEn ? "Done" : "完成"}
            </button>
          )}
        </footer>
      </section>
    </div>
  );
}
