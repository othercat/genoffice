const { execFileSync } = require('node:child_process')
const { mkdirSync, copyFileSync } = require('node:fs')
const { join } = require('node:path')

module.exports = function buildPreview(app, version, arch) {
  const contents = join(app, 'Contents/PlugIns/GenOfficePreview.appex/Contents')
  const resources = join(contents, 'Resources')
  mkdirSync(resources, { recursive: true })
  mkdirSync(join(contents, 'MacOS'), { recursive: true })
  require('esbuild').buildSync({
    entryPoints: [join(__dirname, '../../docs/src/renderer/quicklook.ts')],
    bundle: true,
    platform: 'browser',
    target: 'safari16',
    minify: true,
    define: { 'process.env.NODE_ENV': '"production"' },
    outfile: join(resources, 'preview.js'),
  })
  copyFileSync(join(__dirname, 'index.html'), join(resources, 'index.html'))
  const info = {
    CFBundleIdentifier: 'com.genoffice.app.quicklook',
    CFBundleExecutable: 'GenOfficePreview',
    CFBundleName: 'GenOffice Preview',
    CFBundleDisplayName: 'GenOffice Preview',
    CFBundlePackageType: 'XPC!',
    CFBundleShortVersionString: version,
    CFBundleVersion: version,
    LSMinimumSystemVersion: '13.0',
    NSExtension: {
      NSExtensionPointIdentifier: 'com.apple.quicklook.preview',
      NSExtensionPrincipalClass: 'GenOfficePreview.Preview',
      NSExtensionAttributes: {
        QLSupportedContentTypes: ['org.openxmlformats.wordprocessingml.document'],
        QLSupportsSearchableItems: false,
      },
    },
  }
  execFileSync('/usr/bin/plutil', ['-convert', 'xml1', '-o', join(contents, 'Info.plist'), '-'], {
    input: JSON.stringify(info),
  })
  execFileSync(
    'xcrun',
    [
      'swiftc',
      '-O',
      '-module-name',
      'GenOfficePreview',
      '-application-extension',
      '-target',
      arch + '-apple-macos13.0',
      '-parse-as-library',
      '-Xlinker',
      '-e',
      '-Xlinker',
      '_NSExtensionMain',
      join(__dirname, 'Preview.swift'),
      '-o',
      join(contents, 'MacOS/GenOfficePreview'),
    ],
    { stdio: 'inherit' },
  )
}
