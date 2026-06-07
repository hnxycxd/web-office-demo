import React, { useEffect, useRef, useState } from "react";
import { EditorServer } from "../utils/editor/server";
import { createFetchProxy } from "../utils/editor/fetch";
import { createXHRProxy } from "../utils/editor/xhr";
import io, { MockSocket } from "../utils/editor/socket";
import { API_JS, APP_ROOT, getDocumentType, PRELOAD_HTML } from "../utils/editor/utils";
import type{ DocEditor } from "../utils/editor/types";

// 定义组件属性接口，遵循变量在上、函数在下的规则
interface OfficeEditorProps {
  // 变量属性
  file?: File | null;
  fileUrl?: string;
  newDocType?: "docx" | "xlsx" | "pptx" | null;
  theme?: "theme-light" | "theme-dark";
  lang?: string;

  // 函数/方法属性
  onSave?: ({ blob, title }: { blob: Blob; title: string }) => void;
  onLoadComplete?: () => void;
}

export const OfficeEditor: React.FC<OfficeEditorProps> = ({
  file = null,
  fileUrl = "",
  newDocType = null,
  theme = "theme-light",
  lang = "zh-CN",
  onSave,
  onLoadComplete,
}) => {
  // 引用和状态定义
  const containerRef = useRef<HTMLDivElement>(null);
  const isDirtyRef = useRef(false);
  const serverRef = useRef<EditorServer | null>(null);
  const editorRef = useRef<DocEditor | null>(null);
  const [loading, setLoading] = useState(true);
  const [errorMsg, setErrorErrorMsg] = useState<string | null>(null);

  // 缓存回调函数，防止因父组件重新渲染导致的回调函数引用变化触发编辑器重载
  const onSaveRef = useRef(onSave);
  const onLoadCompleteRef = useRef(onLoadComplete);

  useEffect(() => {
    onSaveRef.current = onSave;
  }, [onSave]);

  useEffect(() => {
    onLoadCompleteRef.current = onLoadComplete;
  }, [onLoadComplete]);

  // 1. 监听 beforeunload 事件，防止未保存的数据丢失
  useEffect(() => {
    const handleBeforeUnload = (e: BeforeUnloadEvent) => {
      if (isDirtyRef.current) {
        e.preventDefault();
        e.returnValue = "";
      }
    };
    window.addEventListener("beforeunload", handleBeforeUnload);
    return () => {
      window.removeEventListener("beforeunload", handleBeforeUnload);
    };
  }, []);

  // 2. 初始化编辑器和服务器
  useEffect(() => {
    let active = true;

    // 实例化 EditorServer 并配置 onSave 回调
    const server = new EditorServer({
      getState: () => ({ plugins: "featured" }),
      onSave: ({ blob, title }) => {
        isDirtyRef.current = false;
        if (onSaveRef.current) {
          onSaveRef.current({ blob, title });
        } else {
          // 默认下载行为
          const url = URL.createObjectURL(blob);
          const a = document.createElement("a");
          a.href = url;
          a.download = title;
          a.click();
          URL.revokeObjectURL(url);
        }
      },
    });
    serverRef.current = server;

    // 绑定 MockSocket 静态监听器
    MockSocket.on("connect", server.handleConnect);
    MockSocket.on("disconnect", server.handleDisconnect);

    // 当 OnlyOffice iframe 准备好时，注入网络代理
    const onAppReady = () => {
      const iframe = document.querySelector<HTMLIFrameElement>(
        'iframe[name="frameEditor"]'
      );
      const win = iframe?.contentWindow as typeof window;
      const iframeDoc = iframe?.contentDocument;
      if (!iframeDoc || !win) {
        console.error("Iframe not loaded or contentWindow not accessible");
        return;
      }

      // 创建 XHR 和 Fetch 代理，拦截 OnlyOffice 的网络请求
      const xhr = createXHRProxy(win.XMLHttpRequest);
      const fetchProxy = createFetchProxy(win);
      const _Worker = win.Worker;

      xhr.use((request: Request) => {
        return server.handleRequest(request);
      });
      fetchProxy.use((request: Request) => {
        return server.handleRequest(request);
      });

      // 覆盖 iframe 内部的全局对象
      Object.assign(win, {
        io: io,
        XMLHttpRequest: xhr,
        fetch: fetchProxy,
        Worker: function (url: string, options?: WorkerOptions) {
          const u = new URL(url, location.origin);
          return new _Worker(
            u.href.replace(u.origin, location.origin),
            options
          );
        },
      });
    };

    // 初始化编辑器配置并实例化 DocsAPI.DocEditor
    const createEditor = () => {
      if (!active) return;

      const doc = server.getDocument();
      const user = server.getUser();
      const documentType = getDocumentType(doc.fileType);

      // 设置客户端版本信息
      server.setClient({
        buildVersion: window.DocsAPI!.DocEditor.version(),
      });

      // 实例化 OnlyOffice 编辑器
      const editor = new window.DocsAPI!.DocEditor("placeholder", {
        document: {
          fileType: doc.fileType,
          key: doc.key,
          title: doc.title,
          url: doc.url,
          permissions: {
            edit: doc.fileType !== "pdf",
            chat: false,
            rename: true,
            protect: true,
            review: false,
            print: true,
          },
        },
        documentType: documentType,
        editorConfig: {
          lang: lang,
          coEditing: {
            mode: "fast",
            change: false,
          },
          user: {
            ...user,
          },
          customization: {
            uiTheme: theme,
            features: {
              spellcheck: {
                change: false,
              },
            },
            logo: {
              visible: false,
            },
          },
        },
        events: {
          onAppReady: () => {
            console.log("[OfficeEditor] App ready");
            onAppReady();
            setLoading(false);
            if (onLoadCompleteRef.current) {
              onLoadCompleteRef.current();
            }
          },
          onDocumentReady: () => {
            console.log("[OfficeEditor] Document ready");
          },
          onDocumentStateChange: (e: { data: boolean }) => {
            console.log("[OfficeEditor] Document state change", e);
            if (e.data) {
              isDirtyRef.current = true;
            }
          },
          onError: (e: unknown) => {
            console.error("[OfficeEditor] Error event:", e);
          },
          onSave: () => {
            console.log("[OfficeEditor] Save event");
            isDirtyRef.current = false;
          },
          onSaveDocument: (e: unknown) => {
            console.log("[OfficeEditor] onSaveDocument event", e);
            isDirtyRef.current = false;
          },
        },
        type: "desktop",
        width: "100%",
        height: "100%",
      });

      editorRef.current = editor;
      Object.assign(window, { editor });
    };

    // 动态加载 OnlyOffice api.js 脚本
    const loadEditorScript = () => {
      if (window.DocsAPI && window.DocsAPI.DocEditor) {
        createEditor();
        return;
      }

      const apiUrl = APP_ROOT + API_JS;
      let script = document.querySelector<HTMLScriptElement>(
        `script[src="${apiUrl}"]`
      );

      if (!script) {
        script = document.createElement("script");
        script.src = apiUrl;
        document.head.appendChild(script);
      }

      script.onload = () => {
        createEditor();
      };
      script.onerror = (e) => {
        console.error("Failed to load DocsAPI script", e);
        setErrorErrorMsg("无法加载 OnlyOffice 编辑器脚本，请检查静态资源部署。");
        setLoading(false);
      };
    };

    // 初始化文档数据源
    const initDocument = async () => {
      try {
        setLoading(true);
        setErrorErrorMsg(null);

        if (newDocType) {
          // 新建空白文档
          server.openNew(newDocType);
        } else if (file) {
          // 打开本地上传的文件
          await server.open(file);
        } else if (fileUrl) {
          // 打开远程 URL 对应的文件
          await server.openUrl(fileUrl);
        } else {
          // 默认新建空白 Word 文档
          server.openNew("docx");
        }

        loadEditorScript();
      } catch (err) {
        console.error("[OfficeEditor] Init document failed:", err);
        setErrorErrorMsg(err instanceof Error ? err.message : "初始化文档失败");
        setLoading(false);
      }
    };

    initDocument();

    // 销毁和清理
    return () => {
      active = false;
      MockSocket.off("connect", server.handleConnect);
      MockSocket.off("disconnect", server.handleDisconnect);

      if (editorRef.current) {
        try {
          editorRef.current.destroyEditor();
        } catch (e) {
          console.error("Error destroying editor:", e);
        }
        editorRef.current = null;
      }
      serverRef.current = null;
    };
  }, [file, fileUrl, newDocType, theme, lang]);

  return (
    <div ref={containerRef} className="relative w-full h-full min-h-[600px] bg-gray-50 border border-gray-200 rounded-lg overflow-hidden">
      {/* 加载遮罩层 */}
      {loading && (
        <div className="absolute inset-0 z-50 flex flex-col items-center justify-center bg-white bg-opacity-90">
          <div className="w-12 h-12 border-4 border-blue-500 border-t-transparent rounded-full animate-spin"></div>
          <p className="mt-4 text-gray-600 font-medium">正在初始化纯前端 OnlyOffice 编辑器...</p>
          <p className="mt-1 text-xs text-gray-400">首次加载需要初始化 WebAssembly 模块，请稍候</p>
        </div>
      )}

      {/* 错误提示层 */}
      {errorMsg && (
        <div className="absolute inset-0 z-50 flex flex-col items-center justify-center bg-red-50 p-6 text-center">
          <div className="w-16 h-16 flex items-center justify-center bg-red-100 text-red-600 rounded-full text-2xl font-bold mb-4">!</div>
          <h3 className="text-lg font-semibold text-red-800 mb-2">加载失败</h3>
          <p className="text-gray-600 max-w-md">{errorMsg}</p>
        </div>
      )}

      {/* OnlyOffice 挂载占位符 */}
      <div className="w-full h-full min-h-[600px]">
        <div id="placeholder" className="w-full h-full min-h-[600px]">
          {/* 预加载 iframe */}
          <iframe
            title="OnlyOffice Preload"
            className="w-0 h-0 hidden"
            src={APP_ROOT + PRELOAD_HTML}
          ></iframe>
        </div>
      </div>
    </div>
  );
};
