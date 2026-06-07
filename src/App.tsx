/* eslint-disable @typescript-eslint/no-explicit-any */
import React, { useState, useEffect } from "react";
import { App as AntdApp, Button, Card, Divider, Upload, Space, Tag, Tooltip } from "antd";
import { 
  FileTextOutlined, 
  FileExcelOutlined, 
  FilePptOutlined, 
  UploadOutlined, 
  HistoryOutlined, 
  CloseOutlined, 
  SaveOutlined,
  FileWordOutlined,
  DeleteOutlined
} from "@ant-design/icons";
import { OfficeEditor } from "./components/OfficeEditor";

// 定义文档接口，遵循变量在上、函数在下的规则
interface DemoDocument {
  // 变量属性
  id: string;
  title: string;
  fileType: "docx" | "xlsx" | "pptx" | "pdf";
  updatedAt: string;
  file?: File | null;
  newDocType?: "docx" | "xlsx" | "pptx" | null;
}

const AppContent: React.FC = () => {
  // 使用 AntdApp.useApp() 直接获取 message 实例
  const { message } = AntdApp.useApp();

  // 状态定义，直接初始化默认模板
  const [documents, setDocuments] = useState<DemoDocument[]>([
    {
      id: "tpl-docx",
      title: "工作周报模板.docx",
      fileType: "docx",
      newDocType: "docx",
      updatedAt: "系统内置",
    },
    {
      id: "tpl-xlsx",
      title: "销售数据统计表.xlsx",
      fileType: "xlsx",
      newDocType: "xlsx",
      updatedAt: "系统内置",
    },
    {
      id: "tpl-pptx",
      title: "产品介绍演示文稿.pptx",
      fileType: "pptx",
      newDocType: "pptx",
      updatedAt: "系统内置",
    }
  ]);
  const [activeDoc, setActiveDoc] = useState<DemoDocument | null>(null);
  const [editorTheme, setEditorTheme] = useState<"theme-light" | "theme-dark">("theme-light");

  // 将 message 挂载到 window.messageApi，确保全局可用
  useEffect(() => {
    if (typeof window !== "undefined") {
      (window as any).messageApi = message;
    }
  }, [message]);

  // 2. 新建空白文档
  const handleCreateNew = ({ type }: { type: "docx" | "xlsx" | "pptx" }) => {
    const extMap = {
      docx: "文档",
      xlsx: "表格",
      pptx: "演示文稿",
    };

    const newDoc: DemoDocument = {
      id: "doc-" + Date.now(),
      title: `未命名${extMap[type]}.${type}`,
      fileType: type,
      newDocType: type,
      updatedAt: new Date().toLocaleTimeString(),
    };

    // 将新文档添加到列表中，并设为当前活动文档
    setDocuments((prev) => [newDoc, ...prev]);
    setActiveDoc(newDoc);
    message.success(`成功新建空白 ${type.toUpperCase()} 文档`);
  };

  // 3. 处理本地 file 上传
  const handleUpload = ({ file }: { file: File }) => {
    const name = file.name;
    const ext = name.split(".").pop()?.toLowerCase() as any;

    if (!["docx", "xlsx", "pptx", "pdf"].includes(ext)) {
      message.error("仅支持上传 .docx, .xlsx, .pptx, .pdf 格式的文件");
      return false;
    }

    const newDoc: DemoDocument = {
      id: "upload-" + Date.now(),
      title: name,
      fileType: ext,
      file: file,
      updatedAt: new Date().toLocaleTimeString(),
    };

    setDocuments((prev) => [newDoc, ...prev]);
    setActiveDoc(newDoc);
    message.success(`成功载入本地文件: ${name}`);
    return false; // 阻止 antd 默认的上传行为
  };

  // 4. 打开已有文档
  const handleOpenDoc = ({ doc }: { doc: DemoDocument }) => {
    setActiveDoc(doc);
    message.info(`正在打开: ${doc.title}`);
  };

  // 5. 删除文档
  const handleDeleteDoc = ({ id, e }: { id: string; e: React.MouseEvent }) => {
    e.stopPropagation(); // 阻止事件冒泡，防止触发打开文档
    setDocuments((prev) => prev.filter((doc) => doc.id !== id));
    
    // 如果删除的是当前活动文档，则清空活动文档
    if (activeDoc?.id === id) {
      setActiveDoc(null);
    }
    message.success("文档已从列表中移除");
  };

  // 6. 保存/导出文档回调
  const handleSave = ({ blob, title }: { blob: Blob; title: string }) => {
    message.loading({ content: "正在保存并转换文件...", key: "save-status" });

    // 模拟保存成功，并执行本地下载
    setTimeout(() => {
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = title;
      a.click();
      URL.revokeObjectURL(url);

      message.success({ content: `文件 "${title}" 导出成功！`, key: "save-status", duration: 3 });

      // 更新最近编辑时间
      if (activeDoc) {
        setDocuments((prev) =>
          prev.map((doc) =>
            doc.id === activeDoc.id
              ? { ...doc, title, updatedAt: new Date().toLocaleTimeString() }
              : doc
          )
        );
      }
    }, 1000);
  };

  // 获取文件类型对应的图标
  const getFileIcon = ({ type }: { type: string }) => {
    if (type === "docx") {
      return <FileWordOutlined className="text-blue-600 text-lg" />;
    } else if (type === "xlsx") {
      return <FileExcelOutlined className="text-green-600 text-lg" />;
    } else if (type === "pptx") {
      return <FilePptOutlined className="text-orange-600 text-lg" />;
    }
    return <FileTextOutlined className="text-red-500 text-lg" />;
  };

  return (
    <div className="flex flex-col h-screen bg-gray-50">
      {/* 顶部导航栏 */}
      <header className="flex items-center justify-between px-6 py-4 bg-white border-b border-gray-200 shadow-sm z-10">
        <div className="flex items-center space-x-3">
          <div className="w-10 h-10 bg-blue-600 rounded-lg flex items-center justify-center text-white font-bold text-xl shadow-md">
            O
          </div>
          <div>
            <h1 className="text-lg font-bold text-gray-800 leading-tight">纯前端 Office 在线编辑与导出</h1>
            <p className="text-xs text-gray-500">基于 ONLYOFFICE Web Apps & SDKJS + WebAssembly (x2t.wasm)</p>
          </div>
        </div>
        <div className="flex items-center space-x-4">
          <Tag color="blue" className="px-3 py-1 text-xs font-medium rounded-full border-none shadow-sm">
            WASM 本地离线驱动
          </Tag>
          <Tag color="green" className="px-3 py-1 text-xs font-medium rounded-full border-none shadow-sm">
            Web Worker 异步转换
          </Tag>
          <Button 
            type="text" 
            onClick={() => setEditorTheme((prev) => prev === "theme-light" ? "theme-dark" : "theme-light")}
            className="text-gray-600 hover:text-blue-600"
          >
            切换主题 ({editorTheme === "theme-light" ? "浅色" : "深色"})
          </Button>
        </div>
      </header>

      {/* 主体内容区 */}
      <div className="flex flex-1 overflow-hidden">
        {/* 左侧控制面板 */}
        <aside className="w-80 bg-white border-r border-gray-200 flex flex-col overflow-y-auto p-5 space-y-6">
          {/* 新建文档区域 */}
          <Card title={<span className="text-sm font-semibold text-gray-700">新建空白文档</span>} size="small" className="shadow-sm border-gray-100">
            <div className="grid grid-cols-3 gap-2">
              <Button 
                type="default" 
                icon={<FileWordOutlined />} 
                onClick={() => handleCreateNew({ type: "docx" })}
                className="flex flex-col items-center justify-center h-16 text-xs text-blue-600 hover:bg-blue-50 border-blue-100 hover:border-blue-300"
              >
                Word
              </Button>
              <Button 
                type="default" 
                icon={<FileExcelOutlined />} 
                onClick={() => handleCreateNew({ type: "xlsx" })}
                className="flex flex-col items-center justify-center h-16 text-xs text-green-600 hover:bg-green-50 border-green-100 hover:border-green-300"
              >
                Excel
              </Button>
              <Button 
                type="default" 
                icon={<FilePptOutlined />} 
                onClick={() => handleCreateNew({ type: "pptx" })}
                className="flex flex-col items-center justify-center h-16 text-xs text-orange-600 hover:bg-orange-50 border-orange-100 hover:border-orange-300"
              >
                PPT
              </Button>
            </div>
          </Card>

          {/* 上传本地文档区域 */}
          <Card title={<span className="text-sm font-semibold text-gray-700">打开本地文档</span>} size="small" className="shadow-sm border-gray-100">
            <Upload 
              beforeUpload={(file) => handleUpload({ file })} 
              showUploadList={false}
              accept=".docx,.xlsx,.pptx,.pdf"
              className="w-full"
            >
              <Button type="primary" icon={<UploadOutlined />} block className="bg-blue-600 hover:bg-blue-700 border-none h-10 shadow-md">
                上传本地 Office 文件
              </Button>
            </Upload>
            <p className="text-[11px] text-gray-400 mt-2 text-center">
              支持 DOCX, XLSX, PPTX, PDF 格式
            </p>
          </Card>

          {/* 最近文档列表 */}
          <div className="flex-1 flex flex-col min-h-0">
            <div className="flex items-center justify-between mb-2 px-1">
              <span className="text-sm font-semibold text-gray-700 flex items-center">
                <HistoryOutlined className="mr-1.5 text-gray-500" />
                文档列表
              </span>
              <span className="text-xs text-gray-400">共 {documents.length} 个</span>
            </div>
            <div className="flex-1 overflow-y-auto border border-gray-100 rounded-lg bg-gray-50">
              {documents.length === 0 ? (
                <div className="py-8 text-gray-400 text-xs text-center">暂无文档，请新建或上传</div>
              ) : (
                <div className="flex flex-col">
                  {documents.map((doc) => (
                    <div
                      key={doc.id}
                      onClick={() => handleOpenDoc({ doc })}
                      className={`px-3 py-2.5 cursor-pointer hover:bg-blue-50 transition-colors border-b border-gray-100 flex items-center justify-between group ${
                        activeDoc?.id === doc.id ? "bg-blue-50 border-l-4 border-l-blue-600" : ""
                      }`}
                    >
                      <div className="flex items-center space-x-3 min-w-0 flex-1">
                        {getFileIcon({ type: doc.fileType })}
                        <div className="min-w-0 flex-1">
                          <Tooltip title={doc.title}>
                            <div className="text-xs font-medium text-gray-700 truncate">{doc.title}</div>
                          </Tooltip>
                          <div className="text-[10px] text-gray-400 mt-0.5">
                            编辑时间: {doc.updatedAt}
                          </div>
                        </div>
                      </div>
                      <Button
                        type="text"
                        size="small"
                        icon={<DeleteOutlined className="text-gray-400 hover:text-red-500" />}
                        onClick={(e) => handleDeleteDoc({ id: doc.id, e })}
                        className="opacity-0 group-hover:opacity-100 transition-opacity"
                      />
                    </div>
                  ))}
                </div>
              )}
            </div>
          </div>
        </aside>

        {/* 右侧主编辑器区域 */}
        <main className="flex-1 flex flex-col bg-gray-100 p-6 overflow-hidden">
          {activeDoc ? (
            <div className="flex-1 flex flex-col space-y-4 h-full">
              {/* 活动文档信息条 */}
              <div className="flex items-center justify-between bg-white px-5 py-3 rounded-lg border border-gray-200 shadow-sm">
                <div className="flex items-center space-x-3 min-w-0">
                  {getFileIcon({ type: activeDoc.fileType })}
                  <div className="min-w-0">
                    <span className="text-sm font-semibold text-gray-800 truncate block">
                      {activeDoc.title}
                    </span>
                    <span className="text-xs text-gray-400 block mt-0.5">
                      格式: {activeDoc.fileType.toUpperCase()} | 状态: 在线编辑中 (WASM 离线版)
                    </span>
                  </div>
                </div>
                <Space>
                  <Button 
                    type="primary" 
                    icon={<SaveOutlined />} 
                    onClick={() => {
                      if (window.editor) {
                        // 触发 OnlyOffice 的保存与下载指令
                        window.editor.downloadAs({});
                      }
                    }}
                    className="bg-blue-600 hover:bg-blue-700 border-none shadow-sm"
                  >
                    保存并导出
                  </Button>
                  <Button 
                    icon={<CloseOutlined />} 
                    onClick={() => setActiveDoc(null)}
                    className="text-gray-600 hover:text-red-500"
                  >
                    关闭编辑器
                  </Button>
                </Space>
              </div>

              {/* 嵌入的 React 编辑器组件 */}
              <div className="flex-1 min-h-0">
                <OfficeEditor
                  key={activeDoc.id}
                  file={activeDoc.file}
                  newDocType={activeDoc.newDocType}
                  theme={editorTheme}
                  onSave={handleSave}
                />
              </div>
            </div>
          ) : (
            /* 欢迎/未选择文档界面 */
            <div className="flex-1 flex flex-col items-center justify-center bg-white rounded-xl border border-gray-200 shadow-sm p-12 text-center max-w-4xl mx-auto my-auto h-[80%]">
              <div className="w-24 h-24 bg-blue-50 rounded-full flex items-center justify-center mb-6 shadow-inner">
                <FileTextOutlined className="text-blue-600 text-4xl" />
              </div>
              <h2 className="text-2xl font-bold text-gray-800 mb-2">欢迎使用纯前端 Office 编辑器</h2>
              <p className="text-gray-500 max-w-md mb-8">
                本示例完美融合了 ONLYOFFICE 核心编辑器架构与 WebAssembly (x2t.wasm) 技术，
                实现了 100% 纯前端、零服务器依赖的 Word、Excel、PPT 在线编辑与导出功能。
              </p>

              <div className="grid grid-cols-3 gap-6 w-full max-w-2xl">
                <Card hoverable onClick={() => handleCreateNew({ type: "docx" })} className="border-gray-100 hover:border-blue-300 hover:shadow-md transition-all cursor-pointer">
                  <FileWordOutlined className="text-blue-600 text-3xl mb-3" />
                  <h3 className="font-semibold text-gray-700 text-sm mb-1">新建 Word 文档</h3>
                  <p className="text-xs text-gray-400">在线编辑 DOCX 格式</p>
                </Card>
                <Card hoverable onClick={() => handleCreateNew({ type: "xlsx" })} className="border-gray-100 hover:border-green-300 hover:shadow-md transition-all cursor-pointer">
                  <FileExcelOutlined className="text-green-600 text-3xl mb-3" />
                  <h3 className="font-semibold text-gray-700 text-sm mb-1">新建 Excel 表格</h3>
                  <p className="text-xs text-gray-400">在线编辑 XLSX 格式</p>
                </Card>
                <Card hoverable onClick={() => handleCreateNew({ type: "pptx" })} className="border-gray-100 hover:border-orange-300 hover:shadow-md transition-all cursor-pointer">
                  <FilePptOutlined className="text-orange-600 text-3xl mb-3" />
                  <h3 className="font-semibold text-gray-700 text-sm mb-1">新建 PPT 幻灯片</h3>
                  <p className="text-xs text-gray-400">在线编辑 PPTX 格式</p>
                </Card>
              </div>

              <Divider className="my-8 text-gray-300">或者</Divider>

              <Upload 
                beforeUpload={(file) => handleUpload({ file })} 
                showUploadList={false}
                accept=".docx,.xlsx,.pptx,.pdf"
              >
                <Button type="primary" size="large" icon={<UploadOutlined />} className="bg-blue-600 hover:bg-blue-700 border-none px-8 h-12 shadow-md">
                  上传并编辑本地 Office 文档
                </Button>
              </Upload>
            </div>
          )}
        </main>
      </div>
    </div>
  );
};

const App: React.FC = () => {
  return (
    <AntdApp>
      <AppContent />
    </AntdApp>
  );
};

export default App;
