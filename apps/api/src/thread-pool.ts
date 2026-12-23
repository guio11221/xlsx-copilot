import { Worker } from "node:worker_threads";

/** O que uma thread responde a cada tarefa. */
export type Reply<Result> = { ok: true; value: Result } | { ok: false; error: unknown };

/** A tarefa passou do tempo, na fila ou executando. */
export class TaskTimeoutError extends Error {}

interface Job<Task, Result> {
  task: Task;
  timer: NodeJS.Timeout;
  resolve: (result: Result) => void;
  reject: (error: unknown) => void;
}

interface Thread<Task, Result> {
  worker: Worker;
  /** A tarefa em execução. Sem ela, a thread está livre. */
  job: Job<Task, Result> | null;
}

interface ThreadPoolOptions {
  /** Threads ao mesmo tempo. Uma fica sempre pronta; as outras só existem enquanto há trabalho. */
  max: number;
  /** Memória de cada uma, em MB. Quem passar disso cai sozinha. */
  memory: number;
}

/**
 * Executa tarefas em threads, uma por vez em cada, com o resto em fila.
 *
 * JavaScript não deixa interromper um cálculo pelo lado de fora. Por isso, uma
 * tarefa que passa do tempo é encerrada junto com a thread dela, e outra thread
 * é aberta para as próximas.
 */
export class ThreadPool<Task, Result> {
  readonly #file: URL;
  readonly #options: ThreadPoolOptions;
  readonly #threads = new Set<Thread<Task, Result>>();
  readonly #queue: Job<Task, Result>[] = [];
  #isClosed = false;

  constructor(file: URL, options: ThreadPoolOptions) {
    this.#file = file;
    this.#options = options;
    // Já aberta, para o primeiro pedido não esperar o motor carregar.
    this.#open();
  }

  /** @throws {TaskTimeoutError} se passar de `timeout` milissegundos, contando a fila */
  run(task: Task, timeout: number): Promise<Result> {
    if (this.#isClosed) return Promise.reject(new Error("As threads já foram encerradas."));
    return new Promise((resolve, reject) => {
      const job: Job<Task, Result> = { task, resolve, reject, timer: setTimeout(() => this.#expire(job), timeout) };
      this.#queue.push(job);
      this.#dispatch();
    });
  }

  /** Encerra tudo, inclusive o que estiver em andamento. */
  async close(): Promise<void> {
    this.#isClosed = true;
    const error = new Error("As threads foram encerradas.");
    for (const job of this.#queue.splice(0)) settle(job, () => job.reject(error));
    await Promise.all([...this.#threads].map((thread) => this.#drop(thread, error)));
  }

  #open(): Thread<Task, Result> {
    const worker = new Worker(this.#file, { resourceLimits: { maxOldGenerationSizeMb: this.#options.memory } });
    const thread: Thread<Task, Result> = { worker, job: null };
    worker.on("message", (reply: Reply<Result>) => this.#finish(thread, reply));
    // Falta de memória e defeitos chegam por aqui. Sem um ouvinte, o Node encerraria o servidor.
    worker.on("error", (error) => void this.#drop(thread, error));
    worker.on("exit", () => void this.#drop(thread, new Error("A thread encerrou no meio da tarefa.")));
    this.#threads.add(thread);
    return thread;
  }

  #dispatch(): void {
    while (this.#queue.length > 0 && !this.#isClosed) {
      const thread = [...this.#threads].find(({ job }) => job === null) ?? (this.#threads.size < this.#options.max ? this.#open() : null);
      if (!thread) return;
      const job = this.#queue.shift()!;
      thread.job = job;
      thread.worker.postMessage(job.task);
    }
  }

  #finish(thread: Thread<Task, Result>, reply: Reply<Result>): void {
    const { job } = thread;
    // A resposta pode cruzar com o fim do tempo. Nesse caso a tarefa já foi respondida.
    if (!job) return;
    thread.job = null;
    settle(job, () => (reply.ok ? job.resolve(reply.value) : job.reject(reply.error)));
    this.#dispatch();
    // Cada thread parada guarda a memória do que gerou por último.
    if (thread.job === null && this.#threads.size > 1) void this.#drop(thread);
  }

  #expire(job: Job<Task, Result>): void {
    const error = new TaskTimeoutError("A tarefa passou do tempo.");
    const position = this.#queue.indexOf(job);
    if (position >= 0) this.#queue.splice(position, 1);
    const thread = [...this.#threads].find((candidate) => candidate.job === job);
    if (thread) void this.#drop(thread, error);
    else settle(job, () => job.reject(error));
  }

  /** Tira uma thread de uso. Se ela tinha uma tarefa, `error` é a resposta. */
  async #drop(thread: Thread<Task, Result>, error?: unknown): Promise<void> {
    // Os avisos de erro e de saída podem vir os dois.
    if (!this.#threads.delete(thread)) return;
    const { job } = thread;
    thread.job = null;
    if (job) settle(job, () => job.reject(error));
    // A vaga aberta serve a quem está na fila.
    this.#dispatch();
    await thread.worker.terminate();
  }
}

function settle({ timer }: { timer: NodeJS.Timeout }, answer: () => void): void {
  clearTimeout(timer);
  answer();
}
