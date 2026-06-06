import { LogisticaDashboardMX } from "./logistica-dashboard-mx";

export default function App() {
  return (
    <div className="min-h-[100dvh] bg-white text-slate-800 pt-10 pb-20 px-4 md:px-6">
      <div className="max-w-7xl mx-auto">
        <header className="mb-8">
          <div className="flex items-center gap-4 mb-4">
            <img
              src="/logo-ecomlabs.png"
              alt="Ecom Labs"
              className="h-28 w-auto object-contain"
            />
          </div>
          <h1 className="font-extrabold text-4xl md:text-5xl mb-2 text-slate-900">
            Dashboard Logístico México
          </h1>
          <p className="text-slate-500 text-sm max-w-md">
            Sube tu reporte diario de Dropi México (.xlsx) y visualiza el estado de tus
            órdenes: despacho por estado y municipio, métricas, productos, paqueterías,
            rentabilidad y flujo de caja. Todo corre en tu navegador.
          </p>
        </header>

        <LogisticaDashboardMX />

        <footer className="mt-16 text-center text-xs text-slate-400 flex items-center justify-center gap-2">
          <img src="/logo-ecomlabs.png" alt="Ecom Labs" className="h-4 w-auto opacity-40" />
          <span>Ecom Labs Logistic Dashboard · Es tuyo: modifícalo a tu gusto</span>
        </footer>
      </div>
    </div>
  );
}
