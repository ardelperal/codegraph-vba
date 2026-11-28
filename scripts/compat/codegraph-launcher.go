// codegraph-launcher — Compatibility shim that resolves the canonical `codegraph`
// CLI to the user's installed @aroman22/codegraph-vba fork (npm or pnpm) without
// relying on broken symlinks to the fork's working tree.
//
// Search order (first match wins):
//  1. %CODEGRAPH_NPM_SHIM% — must be an absolute path; a relative value is
//     rejected. When set, it is authoritative: an unusable value is an error.
//  2. `npm root -g` + /@aroman22/codegraph-vba/npm-shim.js — the CURRENT global
//     install. Bounded by a 2s timeout; on timeout or error the launcher falls
//     through to the fixed candidates. It runs first on purpose so a stale old
//     install under %USERPROFILE%\node_modules never wins over it.
//  3. Fixed candidates: %APPDATA%\npm, pnpm global, %USERPROFILE%\node_modules,
//     then common Linux / macOS prefixes.
//
// Every candidate is verified with os.Stat and resolved with
// filepath.EvalSymlinks, so dead symlinks are skipped and node receives the real
// path. node is resolved via exec.LookPath so the user's PATH wins; no shell, no
// cmd.exe double-expansion. Exit codes are propagated verbatim so MCP server
// failures surface as MCP errors, not silent 0.
package main

import (
	"context"
	"fmt"
	"os"
	"os/exec"
	"path/filepath"
	"strings"
	"time"
)

// npmRootTimeout bounds `npm root -g` so a stalled npm never hangs the MCP server.
const npmRootTimeout = 2 * time.Second

// npmRootWaitDelay bounds how long we wait for npm's pipes after the timeout
// kills it. On Windows npm is npm.cmd -> cmd.exe -> node; killing cmd.exe leaves
// node holding stdout open, and without WaitDelay Output() would block on it.
const npmRootWaitDelay = 500 * time.Millisecond

func main() {
	npmShim, err := findNpmShim()
	if err != nil {
		fmt.Fprintf(os.Stderr, "codegraph compatibility error: %v\n", err)
		os.Exit(9009)
	}

	node, err := exec.LookPath("node")
	if err != nil {
		// On Windows, LookPath("node") still finds node.exe via PATHEXT, so this
		// error path is the same on every platform: the user has no Node runtime
		// on PATH at all.
		fmt.Fprintln(os.Stderr, "codegraph compatibility error: node was not found on PATH.")
		os.Exit(9009)
	}

	child := exec.Command(node, append([]string{npmShim}, os.Args[1:]...)...)
	child.Stdin = os.Stdin
	child.Stdout = os.Stdout
	child.Stderr = os.Stderr
	child.Env = os.Environ()
	if dir, derr := os.Getwd(); derr == nil {
		child.Dir = dir
	}

	if err := child.Run(); err != nil {
		if exitErr, ok := err.(*exec.ExitError); ok {
			os.Exit(exitErr.ExitCode())
		}
		fmt.Fprintf(os.Stderr, "codegraph compatibility error: %v\n", err)
		os.Exit(1)
	}
}

// shimLookup holds the inputs of the shim search so tests can inject them.
type shimLookup struct {
	home     string
	override string
	npmRoot  func() (string, error)
}

func findNpmShim() (string, error) {
	home, herr := os.UserHomeDir()
	if herr != nil || home == "" {
		home = os.Getenv("USERPROFILE")
	}
	return shimLookup{
		home:     home,
		override: strings.TrimSpace(os.Getenv("CODEGRAPH_NPM_SHIM")),
		npmRoot:  discoverNpmRoot,
	}.find()
}

func (l shimLookup) find() (string, error) {
	if l.override != "" {
		if !filepath.IsAbs(l.override) {
			return "", fmt.Errorf("CODEGRAPH_NPM_SHIM must be an absolute path to npm-shim.js, got %q", l.override)
		}
		resolved, ok, err := resolveShim(l.override)
		if err != nil {
			return "", fmt.Errorf("CODEGRAPH_NPM_SHIM=%s: %w", l.override, err)
		}
		if ok {
			return resolved, nil
		}
	}

	if l.home == "" {
		return "", fmt.Errorf("could not resolve user home directory")
	}

	// First try the real npm global root via `npm root -g`. This respects any
	// custom npm prefix and keeps a stale install at a fixed path from winning.
	if l.npmRoot != nil {
		if npmRoot, err := l.npmRoot(); err == nil && npmRoot != "" {
			if shim, ok, _ := resolveShim(filepath.Join(npmRoot, "@aroman22", "codegraph-vba", "npm-shim.js")); ok {
				return shim, nil
			}
		}
	}

	home := l.home
	candidates := []string{
		// Windows
		filepath.Join(home, "AppData", "Roaming", "npm", "node_modules", "@aroman22", "codegraph-vba", "npm-shim.js"),
		filepath.Join(home, "AppData", "Local", "pnpm", "global", "5", "node_modules", "@aroman22", "codegraph-vba", "npm-shim.js"),
		filepath.Join(home, "node_modules", "@aroman22", "codegraph-vba", "npm-shim.js"),
		// Linux / macOS
		filepath.Join(home, ".npm-global", "lib", "node_modules", "@aroman22", "codegraph-vba", "npm-shim.js"),
		filepath.Join(home, ".local", "lib", "node_modules", "@aroman22", "codegraph-vba", "npm-shim.js"),
		filepath.Join(home, ".npm", "lib", "node_modules", "@aroman22", "codegraph-vba", "npm-shim.js"),
		"/usr/local/lib/node_modules/@aroman22/codegraph-vba/npm-shim.js",
		"/usr/lib/node_modules/@aroman22/codegraph-vba/npm-shim.js",
	}

	for _, raw := range candidates {
		resolved, ok, err := resolveShim(raw)
		if err != nil {
			continue
		}
		if ok {
			return resolved, nil
		}
	}

	return "", fmt.Errorf("npm-shim.js not found for @aroman22/codegraph-vba. Tried: npm root -g; %s", strings.Join(candidates, "; "))
}

func discoverNpmRoot() (string, error) {
	npm, err := exec.LookPath("npm")
	if err != nil {
		return "", err
	}
	return npmRootVia(npm, npmRootTimeout)
}

// npmRootVia runs `<npm> root -g` and gives up after timeout.
func npmRootVia(npm string, timeout time.Duration) (string, error) {
	ctx, cancel := context.WithTimeout(context.Background(), timeout)
	defer cancel()
	cmd := exec.CommandContext(ctx, npm, "root", "-g")
	cmd.WaitDelay = npmRootWaitDelay
	out, err := cmd.Output()
	if ctx.Err() != nil {
		return "", fmt.Errorf("npm root -g timed out after %s", timeout)
	}
	if err != nil {
		return "", err
	}
	return strings.TrimSpace(string(out)), nil
}

func resolveShim(path string) (string, bool, error) {
	info, err := os.Stat(path)
	if err != nil {
		return "", false, err
	}
	if info.IsDir() {
		return "", false, fmt.Errorf("%s is a directory", path)
	}
	resolved, err := filepath.EvalSymlinks(path)
	if err != nil {
		// Stat followed the path, so this is unexpected; fall back to the
		// original path because the launcher still needs to error cleanly.
		return path, true, nil
	}
	if rinfo, serr := os.Stat(resolved); serr != nil || rinfo.IsDir() {
		// Symlink target is broken or a directory; treat as missing.
		return "", false, fmt.Errorf("symlink target %q is unusable", resolved)
	}
	return resolved, true, nil
}
