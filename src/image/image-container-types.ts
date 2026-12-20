export interface ImageDimensions { width: number; height: number }
export interface ImageContainer extends ImageDimensions { frames: number; orientation?: number; staticAlpha?: true }
