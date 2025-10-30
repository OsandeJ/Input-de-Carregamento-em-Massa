import BulkUploader from './components/BulkUploader'

const App = () => (
  <main className="mx-auto flex min-h-screen max-w-5xl flex-col gap-10 px-4 py-12 sm:px-6 lg:px-8">
    <header className="space-y-3">
      <p className="inline-flex items-center gap-2 text-sm font-medium text-black/60">
        <span className="h-2 w-2 rounded-full bg-amber-400" />
        Operações · Função isolada
      </p>
      <h1 className="text-3xl font-semibold text-red-500/70 sm:text-4xl">
        Input de carregamento em massa
      </h1>
    </header>

    <BulkUploader />
  </main>
)

export default App
