import { useEffect, useRef } from "react";
import * as THREE from "three";

// three.js-Partikelfeld hinter dem Dashboard.
// Punkte treiben nach oben, Kamera folgt der Maus (Parallaxe).
// reduced-motion -> nur ein statisches Standbild.

// runder Glow als Punkt-Textur
function makeDotTexture() {
  const c = document.createElement("canvas");
  c.width = c.height = 64;
  const ctx = c.getContext("2d");
  const g = ctx.createRadialGradient(32, 32, 0, 32, 32, 32);
  g.addColorStop(0, "rgba(255,255,255,1)");
  g.addColorStop(0.2, "rgba(255,214,130,1)");
  g.addColorStop(0.5, "rgba(255,190,80,0.55)");
  g.addColorStop(1, "rgba(255,180,60,0)");
  ctx.fillStyle = g;
  ctx.fillRect(0, 0, 64, 64);
  const t = new THREE.CanvasTexture(c);
  return t;
}

export default function Backdrop({ reduce = false }) {
  const ref = useRef(null);

  useEffect(() => {
    const mount = ref.current;
    if (!mount) return;

    const W = () => mount.clientWidth || window.innerWidth;
    const H = () => mount.clientHeight || window.innerHeight;

    const scene = new THREE.Scene();
    const camera = new THREE.PerspectiveCamera(60, W() / H(), 0.1, 1000);
    camera.position.z = 62;

    const renderer = new THREE.WebGLRenderer({ alpha: true, antialias: true });
    renderer.setPixelRatio(Math.min(window.devicePixelRatio, 2));
    renderer.setSize(W(), H());
    mount.appendChild(renderer.domElement);

    // Partikel
    const N = 140;
    const geo = new THREE.BufferGeometry();
    const pos = new Float32Array(N * 3);
    const speed = new Float32Array(N);
    for (let i = 0; i < N; i++) {
      pos[i * 3] = (Math.random() - 0.5) * 150;
      pos[i * 3 + 1] = (Math.random() - 0.5) * 100;
      pos[i * 3 + 2] = (Math.random() - 0.5) * 60;
      speed[i] = 0.03 + Math.random() * 0.08;
    }
    geo.setAttribute("position", new THREE.BufferAttribute(pos, 3));

    const sprite = makeDotTexture();
    const mat = new THREE.PointsMaterial({
      size: 2.3,
      map: sprite,
      color: 0xf5b841,
      transparent: true,
      opacity: 0.65,
      depthWrite: false,
      blending: THREE.AdditiveBlending,
    });
    const points = new THREE.Points(geo, mat);
    scene.add(points);

    // Maus -> Parallaxe
    let mx = 0, my = 0;
    const onMove = (e) => {
      mx = e.clientX / window.innerWidth - 0.5;
      my = e.clientY / window.innerHeight - 0.5;
    };
    window.addEventListener("pointermove", onMove);

    // render loop
    let raf = 0;
    const p = geo.attributes.position.array;
    const render = () => {
      for (let i = 0; i < N; i++) {
        p[i * 3 + 1] += speed[i];
        if (p[i * 3 + 1] > 50) p[i * 3 + 1] = -50;
      }
      geo.attributes.position.needsUpdate = true;
      points.rotation.y += 0.0005;
      camera.position.x += (mx * 16 - camera.position.x) * 0.035;
      camera.position.y += (-my * 9 - camera.position.y) * 0.035;
      camera.lookAt(0, 0, 0);
      renderer.render(scene, camera);
      raf = requestAnimationFrame(render);
    };

    if (reduce) {
      renderer.render(scene, camera); // ein Frame reicht
    } else {
      render();
    }

    // resize
    const onResize = () => {
      camera.aspect = W() / H();
      camera.updateProjectionMatrix();
      renderer.setSize(W(), H());
    };
    window.addEventListener("resize", onResize);

    // aufräumen, sonst leakt WebGL beim Re-Mount
    return () => {
      cancelAnimationFrame(raf);
      window.removeEventListener("pointermove", onMove);
      window.removeEventListener("resize", onResize);
      geo.dispose();
      mat.dispose();
      sprite.dispose();
      renderer.dispose();
      if (renderer.domElement.parentNode === mount) {
        mount.removeChild(renderer.domElement);
      }
    };
  }, [reduce]);

  return <div ref={ref} className="fc-backdrop" aria-hidden="true" />;
}
