// Optional integration tests: node scripts/test-media-downloads.mjs [compiled-test-exe]
import { spawn, execFileSync } from 'node:child_process';
import { once } from 'node:events';
import { mkdtempSync, readFileSync, readdirSync, realpathSync, rmSync } from 'node:fs';
import { createServer } from 'node:http';
import { basename, delimiter, dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = fileURLToPath(new URL('../', import.meta.url));
const tools = join(root, 'target', 'release', 'tools', 'ffmpeg');
const target = realpathSync(join(root, 'target'));
const work = mkdtempSync(join(target, 'amigafm-media-test-'));
const files = new Map();

function serve(req, res) {
    if (req.url === '/live') {
        const sample = files.get('/amiga.mp3');
        const audio = Buffer.concat([sample, sample]);
        let block = 0;
        res.writeHead(200, {'Content-Type':'audio/mpeg', 'icy-name':'Radio', 'icy-metaint':'8192'});
        const timer = setInterval(() => {
            const start = block * 8192 % sample.length;
            res.write(audio.subarray(start, start + 8192));
            res.write(Buffer.from([1]));
            res.write("StreamTitle='" + (block++ < 6 ? 'A' : 'B') + "';");
            if (block === 18) res.end();
        }, 850);
        res.on('close', () => clearInterval(timer));
        return;
    }
    const data = files.get(req.url);
    if (!data) {
        res.writeHead(404);
        res.end();
        return;
    }
    const type = req.url.endsWith('.m3u8') ? 'application/vnd.apple.mpegurl' :
        req.url.endsWith('.ts') ? 'video/mp2t' : req.url === '/multi' ? 'text/html' : 'audio/mpeg';
    res.writeHead(200, {'Content-Length':data.length, 'Content-Type':type});
    res.end(req.method === 'HEAD' ? undefined : data);
}

const server = createServer(serve);
try {
    execFileSync(join(tools, 'ffmpeg.exe'), [
        '-nostdin', '-hide_banner', '-loglevel', 'error', '-f', 'lavfi', '-i', 'sine=frequency=250:duration=14',
        '-filter:a', 'volume=0.1', '-c:a', 'libmp3lame', 'amiga.mp3',
        '-filter:a', 'volume=0.1', '-c:a', 'aac', '-hls_time', '2', '-hls_playlist_type', 'vod', '-f', 'hls', 'test.m3u8'
    ], {cwd:work, windowsHide:true});
    for (const name of readdirSync(work)) files.set('/' + name, readFileSync(join(work, name)));
    files.set('/first.mp3', files.get('/amiga.mp3'));
    files.set('/second.mp3', files.get('/amiga.mp3'));
    files.set('/multi', Buffer.from('<html><head><title>Two songs</title></head><body>' +
        '<audio src="/first.mp3" controls></audio><audio src="/second.mp3" controls></audio></body></html>'));
    server.listen(0, '127.0.0.1');
    await once(server, 'listening');
    const base = 'http://127.0.0.1:' + server.address().port;
    const tests = ['--ignored', '--test-threads=1', 'downloads::tests::yt_dlp',
        'stream_player::tests::hls_decode', 'stream_player::tests::icy_recording'];
    const binary = process.argv[2] && resolve(process.argv[2]);
    const env = {...process.env,
        LOCALAPPDATA:work, APPDATA:work, AMIGAFM_BASS_DLL:join(root, 'x64', 'bass.dll'),
        AMIGAFM_LOCAL_MEDIA_FIXTURE:base + '/amiga.mp3', AMIGAFM_LOCAL_HLS_FIXTURE:base + '/test.m3u8',
        AMIGAFM_LOCAL_MULTI_FIXTURE:base + '/multi', AMIGAFM_LOCAL_ICY_FIXTURE:base + '/live'};
    const pathKey = Object.keys(env).find(key => key.toLowerCase() === 'path');
    env[pathKey] = tools + delimiter + env[pathKey];
    const child = spawn(binary || 'cargo', binary ? tests : ['test', '--locked', '--release', '--', ...tests],
        {cwd:root, env, windowsHide:true, stdio:'inherit'});
    const [code] = await once(child, 'close');
    process.exitCode = code ?? 1;
} finally {
    server.close();
    server.closeAllConnections();
    const cleanup = realpathSync(work);
    if (dirname(cleanup) !== target || !/^amigafm-media-test-[a-zA-Z0-9]{6}$/.test(basename(cleanup))) {
        throw new Error('Unexpected temporary directory: ' + cleanup);
    }
    rmSync(cleanup, {recursive:true, force:true, maxRetries:3});
}
