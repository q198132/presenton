import React from "react";
import Header from "@/app/(presentation-generator)/(dashboard)/dashboard/components/Header";

export const APIKeyWarning: React.FC = () => {
  return (
    <div className="min-h-screen font-roboto bg-gradient-to-br from-slate-50 to-slate-100">
      <Header />
      <div className="flex items-center justify-center aspect-video mx-auto px-6">
        <div className="text-center space-y-2 my-6 bg-white p-10 rounded-lg shadow-lg">
          <h1 className="text-xl font-bold text-gray-900">
            请配置 LLM_API_KEY 以启用 AI 模板创建功能
          </h1>
          <p className="text-lg text-gray-600 max-w-2xl mx-auto">
            支持 DashScope Qwen、OpenAI GPT 等多种模型。请在设置或环境变量中配置 LLM_API_KEY。
          </p>
        </div>
      </div>
    </div>
  );
}; 