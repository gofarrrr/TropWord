export interface CliArgs {
  workspace?: string;
  port?: number;
  author?: string;
  host?: string;
  dev?: boolean;
  noOpen?: boolean;
  demo?: boolean;
  noPrintToken?: boolean;
}

export function parseCliArgs(argv: string[]): CliArgs {
  const args: CliArgs = {};
  for (let i = 0; i < argv.length; i++) {
    const token = argv[i];
    if (token === '--workspace' && argv[i + 1]) args.workspace = argv[++i];
    else if (token === '--port' && argv[i + 1]) args.port = Number(argv[++i]);
    else if (token === '--author' && argv[i + 1]) args.author = argv[++i];
    else if (token === '--host' && argv[i + 1]) args.host = argv[++i];
    else if (token === '--dev') args.dev = true;
    else if (token === '--no-open') args.noOpen = true;
    else if (token === '--demo') args.demo = true;
    else if (token === '--no-print-token') args.noPrintToken = true;
  }
  return args;
}
