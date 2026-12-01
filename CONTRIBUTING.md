# Contributing to Docjure

This document contains information for building, testing, and releasing the
Docjure library. If you are looking for how to use the library in a client
application, see the [README.md](README.md).

## Building and testing using Leiningen

We use [Leiningen](http://github.com/technomancy/leiningen) as a build tool
since the project started long before `deps.edn`.

The Apache POI dependencies will be downloaded by `lein deps`.

Run the following commands to build and test the library:

```sh
lein deps     # download dependencies, i.e. Apache POI
lein compile
lein test     # run the test on the current Clojure
```

Supported Clojure version are configured in [`project.clj`](project.clj). Run
the tests on all supported Clojure versions like this:

```sh
lein all test
```

Additional checks:

```sh
lein nvd check
lein ancient
lein clj-kondo
```

## Releasing to Clojars

### First: Tag the Release

First, **remember to tag releases in Git** so we know the code for each
release.

You can list tags with `git tag -n`, and create a tag with

```sh
git tag -a TAGNAME -m 'Tag comment'
```

We use the version number as tag name with a
release comment, _e.g._:

```sh
git tag -a v1.23.0 -m "Release 1.23.0"`.
```

Remember to push the tag, `git push origin TAG_NAME`, _e.g._

```sh
git push origin v1.23.0
```

## Then: Deploy the jar

To release, provide your Clojars _username_ and _deployment token_ (not your
account password). Generate a deployment token by logging in to Clojars. Tokens
expire, so check whether yours needs to be renewed if deployment fails.

```sh
lein deploy clojars
```

Releases must be signed with a GPG key. GPG keys expire and must be renewed
periodically; check their status with:

```sh
gpg --list-keys
```

See `lein help deploy` and `lein help gpg` for more information.
