import { expect } from 'chai';

// The script of the publish workflow
const { nextVersion } = require('../.github/scripts/next-version.cjs') as { nextVersion: (packageVersion: string, published: string[]) => string };

describe('The version that the publish workflow publishes', () => {
    it('starts a minor version on patch 0', () => {
        expect(nextVersion('6.0.0', [])).to.equal('6.0.0');
        expect(nextVersion('6.1.0', ['6.0.0', '6.0.1'])).to.equal('6.1.0');
    });

    it('gives the patch after the last patch of the minor version', () => {
        expect(nextVersion('6.0.0', ['6.0.0', '6.0.2', '6.0.1', '6.1.0', '7.0.4'])).to.equal('6.0.3');
        expect(nextVersion('6.0.0', ['6.0.9', '6.0.10'])).to.equal('6.0.11');
    });

    it('takes only the major and minor version from package.json', () => {
        expect(nextVersion('6.2.7', ['6.2.0'])).to.equal('6.2.1');
    });

    it('does not count the prereleases and the other packages', () => {
        expect(nextVersion('6.0.0', ['6.0.0-beta.1', '5.0.4', '60.0.1'])).to.equal('6.0.0');
    });

    it('can be the version that package.json has already', function () {
        // npm takes some time to start
        this.timeout(20000);
        const { execSync } = require('node:child_process') as { execSync: (command: string, options: object) => string };
        const fs = require('node:fs') as {
            copyFileSync: (from: string, to: string) => void;
            mkdtempSync: (prefix: string) => string;
            readFileSync: (path: string, encoding: string) => string;
            rmSync: (path: string, options: object) => void;
        };
        const { tmpdir } = require('node:os') as { tmpdir: () => string };
        const { version } = require('../package.json') as { version: string };
        const [command] = /npm version .*/.exec(fs.readFileSync('.github/workflows/publish.yml', 'utf8'))!;
        const folder = fs.mkdtempSync(`${tmpdir()}/gridwell-`);
        try {
            fs.copyFileSync('package.json', `${folder}/package.json`);
            const output = execSync(command.replace('$VERSION', version), { cwd: folder, encoding: 'utf8', stdio: 'pipe' });
            expect(output.trim()).to.equal(`v${version}`);
        } finally {
            fs.rmSync(folder, { recursive: true });
        }
    });

    it('fails on a version that is not a version', () => {
        expect(() => nextVersion('next', [])).to.throw('not a version');
    });
});
