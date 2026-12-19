import React, { useState } from 'react';
import { CareSenseProvider, useCareSense } from './hooks/useCareSense';
import { Header } from './components/layout/Header';
import { Sidebar } from './components/layout/Sidebar';
import { Footer } from './components/layout/Footer';
import { ToastContainer } from './components/common/ToastContainer';
import { OfflineIndicator } from './components/common/OfflineIndicator';

import { DashboardView } from './views/DashboardView';
import { PatientsView } from './views/PatientsView';
import { RiskMonitoringView } from './views/RiskMonitoringView';
import { AlertsView } from './views/AlertsView';
import { AnalyticsView } from './views/AnalyticsView';
import { ModelInsightsView } from './views/ModelInsightsView';
import { SimulationLabView } from './views/SimulationLabView';
import { PrototypeStreamView } from './views/PrototypeStreamView';
import { ReportsView } from './views/ReportsView';
import { SettingsView } from './views/SettingsView';
import { AdminPanelView } from './views/AdminPanelView';
import { MetricHistoryModal } from './components/common/MetricHistoryModal';

const MainLayout: React.FC = () => {
  const {
    activeTab,
    activeMetricHistory,
    isMetricHistoryOpen,
    closeMetricHistory,
    activePatientData,
  } = useCareSense();
  const [isSidebarCollapsed, setIsSidebarCollapsed] = useState(false);
  const [isMobileSidebarOpen, setIsMobileSidebarOpen] = useState(false);

  return (
    <div className="flex min-h-screen bg-slate-50 text-slate-900 antialiased font-sans">
      {/* Toast Notification Layer */}
      <ToastContainer />

      {/* Persistent Offline Banner (shows only when connection drops) */}
      <OfflineIndicator variant="banner" />

      {/* Metric History Micro-Window Popup Modal */}
      <MetricHistoryModal
        data={activeMetricHistory}
        isOpen={isMetricHistoryOpen}
        onClose={closeMetricHistory}
        patientCode={activePatientData?.patient.patient_code}
        icuBed={activePatientData?.patient.icu_bed}
      />

      {/* Side Navigation Bar */}
      <Sidebar
        isCollapsed={isSidebarCollapsed}
        onToggleCollapse={() => setIsSidebarCollapsed(!isSidebarCollapsed)}
        isMobileOpen={isMobileSidebarOpen}
        onCloseMobile={() => setIsMobileSidebarOpen(false)}
      />

      {/* Main Content Area */}
      <div className="flex flex-1 flex-col min-w-0 pb-16 lg:pb-0">
        {/* Top Header */}
        <Header onToggleSidebarMobile={() => setIsMobileSidebarOpen(true)} />

        {/* View Routing */}
        <main className="flex-1 px-4 py-6 sm:px-6 lg:px-8 max-w-7xl w-full mx-auto">
          {activeTab === 'dashboard' && <DashboardView />}
          {activeTab === 'patients' && <PatientsView />}
          {activeTab === 'risk-monitoring' && <RiskMonitoringView />}
          {activeTab === 'alerts' && <AlertsView />}
          {activeTab === 'analytics' && <AnalyticsView />}
          {activeTab === 'model-insights' && <ModelInsightsView />}
          {activeTab === 'simulation' && <SimulationLabView />}
          {activeTab === 'prototype' && <PrototypeStreamView />}
          {activeTab === 'reports' && <ReportsView />}
          {activeTab === 'settings' && <SettingsView />}
          {activeTab === 'admin' && <AdminPanelView />}
        </main>

        {/* Clinical Disclaimer Footer */}
        <Footer />
      </div>
    </div>
  );
};

class AppErrorBoundary extends React.Component<
  { children: React.ReactNode },
  { error: Error | null }
> {
  constructor(props: { children: React.ReactNode }) {
    super(props);
    this.state = { error: null };
  }

  static getDerivedStateFromError(error: Error) {
    return { error };
  }

  render() {
    if (this.state.error) {
      return (
        <div className="min-h-screen bg-slate-50 flex items-center justify-center p-6">
          <div className="max-w-lg w-full bg-white border border-red-200 rounded-xl shadow-sm p-6 space-y-4">
            <h1 className="text-lg font-semibold text-red-700">
              SepsisGuard UI Error
            </h1>
            <p className="text-sm text-slate-600">
              A rendering error occurred. Clearing cached service workers and reloading usually resolves stale bundle issues.
            </p>
            <pre className="text-xs bg-slate-100 text-slate-800 p-3 rounded-lg overflow-auto max-h-40">
              {this.state.error.message}
            </pre>
            <button
              type="button"
              onClick={async () => {
                if ('serviceWorker' in navigator) {
                  const regs = await navigator.serviceWorker.getRegistrations();
                  await Promise.all(regs.map((r) => r.unregister()));
                }
                if ('caches' in window) {
                  const keys = await caches.keys();
                  await Promise.all(keys.map((k) => caches.delete(k)));
                }
                window.location.reload();
              }}
              className="px-4 py-2 bg-teal-600 text-white text-sm font-medium rounded-lg hover:bg-teal-700"
            >
              Reset Cache &amp; Reload
            </button>
          </div>
        </div>
      );
    }
    return this.props.children;
  }
}

export default function App() {
  React.useEffect(() => {
    if (import.meta.env.DEV && 'serviceWorker' in navigator) {
      navigator.serviceWorker.getRegistrations().then((regs) => {
        regs.forEach((r) => r.unregister());
      });
    }
  }, []);

  return (
    <AppErrorBoundary>
      <CareSenseProvider>
        <MainLayout />
      </CareSenseProvider>
    </AppErrorBoundary>
  );
}
