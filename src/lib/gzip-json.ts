export async function gzipJson(value: unknown): Promise<Blob> {
  const json = new Blob([JSON.stringify(value)]);
  const stream = json.stream().pipeThrough(new CompressionStream("gzip"));
  return await new Response(stream).blob();
}
