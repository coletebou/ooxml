import { describe, expect, it } from 'vitest';
import { parseXml } from '../xml';
import { newShape } from './shape-model';
import { shapeSvg } from './shape-svg';

const shadow = (rotateWithShape?: boolean) => ({
	effects: [
		{
			kind: 'outerShadow' as const,
			blurRadiusEmu: 40000,
			distanceEmu: 23000,
			directionAngle: 5400000,
			...(rotateWithShape === undefined ? {} : { rotateWithShape }),
			color: { kind: 'srgb' as const, value: '000000', transforms: [] },
		},
	],
});

/** The `g` carrying the shadow filter, and whether a rotating `g` lies inside it. */
function shadowHost(svg: string) {
	const root = parseXml(svg).documentElement!;
	const all = [...root.getElementsByTagName('g')];
	const host = all.find((node) => node.getAttribute('filter')?.includes('-shadow'))!;
	const rotated = (node: Element) =>
		[...node.getElementsByTagName('g')].some((child) =>
			(child.getAttribute('transform') ?? '').includes('rotate('),
		);
	return { host, rotatesInside: rotated(host), rotatesItself: !!host.getAttribute('transform') };
}

describe('the shadow of a rotated shape (rotWithShape)', () => {
	const rotated = (rotateWithShape?: boolean) => ({
		...newShape('homePlate'),
		rotation: 180,
		effects: shadow(rotateWithShape),
	});

	it('stays below the shape on the page when the shadow does not rotate with it', () => {
		const { host, rotatesInside, rotatesItself } = shadowHost(
			shapeSvg(rotated(false) as never, 100, 40)!,
		);
		// The filter lies outside the rotation, so a downward offset is downward on the page.
		expect(host.getAttribute('transform')).toBeNull();
		expect(rotatesInside).toBe(true);
		expect(rotatesItself).toBe(false);
	});

	it('turns with the shape when the shadow rotates with it', () => {
		for (const flag of [true, undefined]) {
			const { host, rotatesInside } = shadowHost(shapeSvg(rotated(flag) as never, 100, 40)!);
			expect(rotatesInside).toBe(false);
			expect(host.getAttribute('transform')).toBeNull();
		}
	});
});
